---
loai: doan
mon_hoc: Hệ thống nhúng
hoc_ky: 1
nam_hoc: 2026-2027
de_tai: Thiết kế hệ thống giám sát nhiệt độ không dây dùng vi điều khiển ESP32
gvhd: TS. Nguyễn Văn A, ThS. Trần Thị B
lop: 23DTV_CLC1
nhom: 3
thoi_gian: 12/2026
ngay_ky: 05/12/2026
thanh_vien:
- Lê Văn C (Trưởng nhóm) | 23200001 | Phần cứng, Báo cáo
- Phạm Thị D | 23200002 | Phần mềm
- Hoàng Văn E | 23200003 | Thuyết trình
---

# LỜI CẢM ƠN

Nhóm xin chân thành cảm ơn TS. Nguyễn Văn A và ThS. Trần Thị B đã tận tình hướng dẫn trong suốt quá trình thực hiện đồ án. Những góp ý của Thầy Cô về phương pháp thiết kế và cách trình bày đã giúp nhóm hoàn thiện sản phẩm và báo cáo này.

Nhóm cũng xin cảm ơn Khoa Điện tử - Viễn thông, Trường Đại học Khoa học Tự nhiên – ĐHQG TP.HCM đã tạo điều kiện về phòng thí nghiệm và thiết bị đo. Do thời gian và kiến thức còn hạn chế, báo cáo khó tránh khỏi thiếu sót; nhóm rất mong nhận được ý kiến đóng góp của Thầy Cô để rút kinh nghiệm cho các đề tài sau. Nhóm xin trân trọng cảm ơn và kính chúc Thầy Cô nhiều sức khỏe, thành công trong công tác giảng dạy và nghiên cứu khoa học.

# TÓM TẮT

Đề tài thiết kế một hệ thống giám sát nhiệt độ không dây gồm nút cảm biến dùng vi điều khiển ESP32 và cảm biến số DS18B20, truyền dữ liệu qua mạng Wi-Fi bằng giao thức MQTT đến máy chủ và hiển thị trên giao diện web. Nhóm thực hiện theo trình tự: tìm hiểu lý thuyết, thiết kế sơ đồ khối, thiết kế phần cứng và phần mềm, sau đó thử nghiệm đo trong 24 giờ để đánh giá sai số và độ ổn định. Kết quả cho thấy hệ thống đo với sai số tuyệt đối dưới 0,5 °C so với nhiệt kế chuẩn, chu kỳ cập nhật 5 s và tỉ lệ mất gói dưới 1 %. Hệ thống có thể mở rộng thêm nhiều nút cảm biến để giám sát kho lạnh hoặc phòng máy chủ.

# DANH SÁCH CHỮ VIẾT TẮT

| Chữ viết tắt | Tiếng Anh | Tiếng Việt |
|---|---|---|
| MQTT | Message Queuing Telemetry Transport | Giao thức truyền thông điệp theo cơ chế xuất bản/đăng ký |
| IoT | Internet of Things | Internet vạn vật |

# GIỚI THIỆU ĐỀ TÀI
## Bối cảnh
Internet vạn vật (Internet of Things – IoT) đang được ứng dụng rộng rãi trong giám sát môi trường [1]. Việc đo nhiệt độ từ xa giúp giảm chi phí vận hành.
## Lý do chọn đề tài
Các thiết bị giám sát thương mại có giá thành cao, khó tùy biến cho phòng thí nghiệm của Khoa.
## Mục tiêu đề tài
- Đo nhiệt độ với sai số không quá 0,5 °C.
- Truyền dữ liệu không dây với chu kỳ 5 s.
- Hiển thị dữ liệu theo thời gian thực trên trình duyệt web.
## Đối tượng và phạm vi thực hiện
Đề tài tập trung vào một nút cảm biến trong phạm vi phủ sóng của một điểm truy cập Wi-Fi; không xét bài toán tiết kiệm năng lượng.
## Phương pháp thực hiện
Tìm hiểu tài liệu, thiết kế – thi công mạch, lập trình nhúng và thực nghiệm đo đạc.
## Bố cục báo cáo
Chương 1 giới thiệu đề tài. Chương 2 trình bày cơ sở lý thuyết. Chương 3 trình bày thiết kế và thực hiện. Chương 4 trình bày kết quả. Chương 5 kết luận.

# CƠ SỞ LÝ THUYẾT
Chương này trình bày các lý thuyết liên quan trực tiếp đến hệ thống [2].
## Cảm biến nhiệt độ số
### Nguyên lý đo
Cảm biến DS18B20 có độ phân giải tối đa 12 bit [3]. Giá trị nhiệt độ được tính theo @eq:nhietdo.

$$ T = \frac{D_{out}}{2^{4}} \cdot 1\,^{\circ}\mathrm{C} $$ {#eq:nhietdo}

trong đó: $T$ là nhiệt độ (°C); $D_{out}$ là giá trị số đọc được từ thanh ghi.

### Ghép nối
Dạng sóng tín hiệu được minh họa ở @fig:dangsong, thông số chính ở @tbl:thongso.

![Dạng sóng tín hiệu mô phỏng](hinh/dangsong.png){#fig:dangsong width=13cm}

Bảng: Thông số cảm biến DS18B20 {#tbl:thongso}
| STT | Thông số | Giá trị | Đơn vị |
|---|:---|---|---|
| 1 | Dải đo | −55 đến 125 | °C |
| 2 | Sai số | ±0,5 | °C |

## Giao thức MQTT
MQTT là giao thức nhẹ theo mô hình xuất bản/đăng ký, phù hợp thiết bị IoT [1], [2]. Công suất tiêu thụ trung bình tính theo @eq:congsuat.

$$ P = \frac{1}{T}\int_0^T v(t)\, i(t)\,dt $$ {#eq:congsuat}

với $v(t)$ là điện áp (V), $i(t)$ là dòng điện (A), $T$ là chu kỳ (s).

# THIẾT KẾ VÀ THỰC HIỆN
## Yêu cầu hệ thống
Hệ thống cần đo nhiệt độ mỗi 5 s và gửi lên máy chủ bằng MQTT.
## Sơ đồ khối tổng quát
Sơ đồ khối tổng quát được trình bày ở @fig:sodokhoi.

![Sơ đồ khối tổng quát của hệ thống](hinh/sodokhoi.png){#fig:sodokhoi}

Khối cảm biến đo nhiệt độ, khối vi điều khiển xử lý và khối truyền thông gửi dữ liệu.
## Thiết kế chi tiết
### Phần mềm
Chương trình chính được trình bày trong Phụ lục A. Lưu đồ giải thuật ở @fig:luudo.

![Lưu đồ giải thuật chương trình chính](hinh/luudo.png){#fig:luudo width=7cm}

## Phân công công việc
Việc phân công được trình bày ở @tbl:phancong.

Bảng: Phân công công việc trong nhóm {#tbl:phancong}
| STT | Họ và tên | Công việc phụ trách | Mức độ hoàn thành |
|---|---|:---|---|
| 1 | Lê Văn C | Thiết kế phần cứng, viết báo cáo | 100% |
| 2 | Phạm Thị D | Lập trình ESP32 và máy chủ | 100% |
| 3 | Hoàng Văn E | Thử nghiệm, thuyết trình | 100% |

# KẾT QUẢ VÀ THẢO LUẬN
## Kết quả thực hiện
Hệ thống hoạt động ổn định trong 24 giờ thử nghiệm.
## Đánh giá kết quả
So sánh với mục tiêu ở @tbl:sosanh.

Bảng: So sánh kết quả với mục tiêu đề ra {#tbl:sosanh}
| STT | Tiêu chí | Mục tiêu | Kết quả đạt được |
|---|---|---|---|
| 1 | Sai số đo | ≤ 0,5 °C | 0,4 °C |
| 2 | Chu kỳ cập nhật | 5 s | 5 s |

# KẾT LUẬN VÀ HƯỚNG PHÁT TRIỂN
## Kết luận
Đề tài đạt các mục tiêu đề ra.
## Hạn chế
Chưa tối ưu năng lượng.
## Hướng phát triển
Bổ sung chế độ ngủ sâu và nhiều nút cảm biến.

# TÀI LIỆU THAM KHẢO
[1] A. Al-Fuqaha, M. Guizani, M. Mohammadi, M. Aledhari, and M. Ayyash, “Internet of Things: A survey on enabling technologies, protocols, and applications,” *IEEE Communications Surveys & Tutorials*, vol. 17, no. 4, pp. 2347–2376, 2015.
[2] OASIS, “MQTT Version 5.0,” OASIS Standard. [Online]. Available: https://docs.oasis-open.org/mqtt/mqtt/v5.0/mqtt-v5.0.html. [Truy cập: 01/12/2026].
[3] Analog Devices, “DS18B20 Programmable Resolution 1-Wire Digital Thermometer,” Datasheet 19-7487, 2019.

# PHỤ LỤC
## Mã nguồn chương trình chính
```cpp
void loop() {
    float t = sensor.getTempCByIndex(0);   // doc nhiet do
    client.publish("lab/temp", String(t).c_str());
    delay(5000);
}
```
