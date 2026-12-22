# Newbie C&B: những gì đã chốt

Cập nhật: 22/12/2026

## Mục tiêu
Web học Excel bằng bài toán của nghề C&B: làm ngay trên bảng tính trong trang, chấm cả kết quả và công thức. Kèm lý thuyết Compensation & Benefits cho người mới vào nghề ở Việt Nam. Đây là web tĩnh, đưa lên Vercel.

## Nội dung
- 7 phần, 35 bài học và 7 bài kiểm tra (mỗi phần 1 bài). Nội dung nằm trong `lessons/p1.html` … `lessons/p7.html`.
  1. Nền tảng: 3 bài
  2. Hợp đồng và thời giờ làm việc: 7 bài
  3. Bảo hiểm xã hội: 9 bài
  4. Thuế thu nhập cá nhân: 5 bài
  5. Chấm công và Payroll: 3 bài
  6. Hệ thống lương: 6 bài
  7. Phúc lợi: 2 bài
- 7 bộ đề Excel trong `files/`. Mỗi file có 2 sheet, "Đề bài" và "Kết quả", tổng cộng 946 công thức. Ô vàng là ô cần điền, dòng xanh lá là ví dụ làm sẵn, ô Kiểm tra báo "Khớp" khi làm đúng.
- Công cụ: tính lương Gross – Net và từ điển 50 thuật ngữ Anh – Việt. Bảng văn bản luật đang áp dụng và sắp có hiệu lực.
- Đã bỏ: trang Đề tổng hợp và trang Tài nguyên.

## Phần học Excel
- 18 bài học hàm (`#ham-1` … `#ham-18`) trong 5 chặng: Làm quen, Điều kiện, Tra cứu, Chữ và ngày, Tổng hợp. Mỗi bài có một bảng tính nhỏ.
- 7 đề (`#de-1` … `#de-7`) lấy nguyên từ sheet Đề bài và Kết quả trong `files/`, mỗi đề 100 điểm.
- Bảng tính viết riêng, không dùng thư viện ngoài, khoảng 80 hàm. Nhận cả dấu `;` lẫn dấu `,`, số hiện kiểu Việt Nam.
- Cách chấm: mỗi ô 50% cho kết quả, 50% cho công thức. Công thức không so chữ với đáp án mà được tính lại trên số liệu đã đổi, nên viết cách khác vẫn đúng. Gõ thẳng đáp số được nửa điểm. Bài học hàm còn yêu cầu dùng hàm đang học hoặc hàm tương đương.
- Đáp án chỉ mở sau khi chấm. Web ghi lại số nhóm đã xem đáp án.
- Bài làm và điểm cao nhất lưu trong trình duyệt. Bản trên Claude lưu thêm theo tài khoản.
- Sheet Đề bài của đề 03, 06, 07 có chữ "Tổng cộng" nằm đè lên ô vàng cần điền. Bản trên web đã chuyển chữ sang cột A, file xlsx chưa sửa.
- Sửa đề trong file xlsx xong thì chạy `python3 cong-cu/xuat-de.py` để tạo lại `excel/de-*.json`.

## Số liệu luật dùng trên web (đến 27/11/2026)
| Thông số | Giá trị | Căn cứ |
|---|---|---|
| Lương tối thiểu vùng I–IV (2026) | 5,31 / 4,73 / 4,14 / 3,70 triệu | NĐ 293/2025 |
| Lương tối thiểu vùng I–IV (từ 01/01/2027) | 5,70 / 5,08 / 4,45 / 4,04 triệu | NĐ 399/2026 |
| Lương cơ sở (từ 01/07/2026) | 2,53 triệu | NĐ 161/2026 |
| Trần BHXH, BHYT | 20 × lương cơ sở = 50,6 triệu | Luật BHXH 2024 |
| Trần BHTN | 20 × lương tối thiểu vùng | Luật Việc làm 74/2025 |
| Người lao động đóng | BHXH 8% · BHYT 1,5% · BHTN 1% = 10,5% | |
| Doanh nghiệp đóng | BHXH 17,5% · BHYT 3% · BHTN 1% + KPCĐ 2% | |
| Giảm trừ gia cảnh | 15,5 triệu bản thân · 6,2 triệu mỗi người phụ thuộc | NQ 110/2025 |
| Biểu thuế TNCN | 5 bậc: 5% / 10% / 20% / 30% / 35%, ngưỡng 10 / 30 / 60 / 100 triệu | Luật Thuế TNCN 109/2025 |

**Cần đối chiếu văn bản gốc:** mức vùng IV năm 2027 (4,04 triệu) và thời điểm áp dụng ngày nghỉ 24/11.

## Thiết kế
- Ý tưởng chủ đạo là phiếu lương và sổ lương: nền trắng lạnh, chữ màu mực xanh (#2440b3), màu đỏ con dấu (#c0262d) chỉ dùng cho logo và dấu "ĐÃ DUYỆT".
- Font: Bricolage Grotesque cho tiêu đề, Be Vietnam Pro cho nội dung, JetBrains Mono cho con số, STIX Two Text cho công thức toán.
- Có cả giao diện sáng và tối.
- Trang chủ: phiếu lương mẫu là bảng tính làm thử được, tiếp theo là 18 bài học hàm rồi 7 đề.
- Trang Lý thuyết C&B (`#ly-thuyet`, là trang chủ cũ):
  - Mở đầu bằng dải 4 số liệu cần nhớ.
  - Chương trình học chia theo phần, mỗi phần thu gọn và mở ra được. Lần đầu vào trang chỉ Phần 1 mở sẵn, trình duyệt nhớ các phần đã mở.
  - Các bài con (1.1, 1.2…) thụt vào trong.
  - Cột phải có "Lộ trình 7 phần". Bấm vào một phần thì phần đó mở ra và trang cuộn tới đúng chỗ.
- Biểu đồ dùng 6 màu tươi, phân biệt rõ, đã kiểm tra với người mù màu:
  - Sáng: #257de0 xanh dương, #f47230 cam, #00b894 xanh ngọc, #f2a600 vàng, #ee7fac hồng, #008a17 xanh lá
  - Tối: #338ced, #e76624, #00a888, #d28e05, #e24d8b, #0aac23
- File Excel đổi màu tiêu đề sang mực xanh #2440b3 và nền nhạt #e5eafb, giữ nguyên ô vàng, dòng xanh lá và màu đỏ.

## Cấu trúc thư mục
```
index.html        trang chính (giao diện, công cụ, điều hướng bằng #hash)
lessons/p1..p7    nội dung bài học của từng phần, được trang chính tải về khi mở bài
files/*.xlsx      7 bộ đề Excel
excel/            phần học Excel: engine.js (tính công thức), grade.js (chấm),
                  lessons.js (18 bài), sheet.js (bảng tính), app.js (các trang), de-*.json (7 đề)
cong-cu/          xuat-de.py chuyển xlsx thành de-*.json
```
Web: https://newbie-cb.vercel.app
Bản xem trước trên Claude (riêng tư): https://claude.ai/artifact/85qAb12BTnmnvkgMnS1dXQ
