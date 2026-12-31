---
name: in-du-toan-g8
description: In file dự toán G8 (.xls, .xlsx) ra PDF bằng phần mềm «In ấn dự toán G8 – bản 8» qua dòng lệnh, chạy ngầm. Dùng khi người dùng muốn in / xuất PDF dự toán G8, in cả thư mục dự toán, in theo file tổng hợp, in khối lượng phân khai, soát dự toán trước khi in, hoặc kiểm tra PDF dự toán có bị cắt chữ.
---

# In dự toán G8

Công cụ: `{{INANG8}}`

Gọi bằng PowerShell: `& "{{INANG8}}" <lệnh> ... --json`. Không cần mở app, không cần bấm nút hay điều khiển màn hình. File gốc không bị sửa. Xem đủ tùy chọn: `--help`.

## Chọn lệnh

| Việc | Lệnh |
|---|---|
| Máy có Excel / LibreOffice không | `may` |
| File có gì (hạng mục, sheet, cột phân khai, chỗ cần xem) | `xem <file \| thư mục>...` |
| In một hay nhiều file, cả thư mục | `in <file \| thư mục>... --ra <thư mục>` |
| Các mục của file tổng và file nguồn | `xem-tong <file tổng>` |
| In theo file tổng | `in-tong <file tổng> --ra <thư mục> [--muc 1,3-5]` |
| PDF còn ô bị cắt chữ không | `soat-pdf <pdf>...` |

File tổng là file Excel có công thức liên kết sang các file dự toán con. Lệnh `in` báo «không phải file dự toán» thì thử `xem-tong`.

## Cách làm

1. Chạy `xem` (hoặc `xem-tong`) trước. Báo người dùng các dòng `can_xem` (ô lỗi, tổng lệch, thiếu tên…). Đây là lỗi trong file của họ: chỉ báo, không tự sửa.
2. In vào một thư mục mới. Công cụ từ chối khi đã có PDF; chỉ thêm `--ghi-de` khi người dùng đồng ý ghi đè.
3. Đọc kết quả: `ok`, trạng thái từng file / mục, `canh_bao`, `con_chu_bi_cat`. Mã thoát 0 xong, 1 có file lỗi, 2 sai tham số.
4. Mở vài trang PDF xem bằng mắt rồi mới báo xong. Báo rõ file nào không in được và lý do.

## Tùy chọn hay dùng

- `--sheet TB,THKP,GTH,DGCT,CT,GT,THVT,THXD`: chi phí thiết bị, tổng hợp kinh phí, giá tổng hợp, đơn giá chi tiết, công trình (bảng khối lượng), giá tháng, tổng hợp vật tư, tổng hợp chi phí xây dựng. **`in-tong` mặc định không in CT**: cần bảng khối lượng hoặc phân khai thì ghi `--sheet` có `CT`.
- `--hm 1,3`: chỉ in các hạng mục này của file nhiều hạng mục.
- Khối lượng phân khai: file nào có cột chèn giữa «Khối lượng» và «Đơn giá» thì tự in kèm ở sheet CT, file không có thì in như thường. Tắt bằng `--khong-phan-khai`.
- `--may excel` hoặc `--may lo` (LibreOffice). In bằng máy này lỗi thì thử máy kia.
- `--kho A3`, `--ghep`, `--an-ma-hieu`, `--tong-cot`, `--luu-excel`, `--du-an "..."`, `--cong-trinh "..."`, `--an-du-an`, `--an-cong-trinh`.

## Lưu ý

- Mỗi file mất khoảng 5–40 giây; file tổng nhiều mục có thể hơn 10 phút. Chạy nền hoặc đặt thời gian chờ đủ dài, hoặc chia bằng `--muc`.
- File tổng chỉ mở file con nằm trong thư mục của nó. Mục báo «nằm ngoài thư mục» thì hỏi người dùng trước khi thêm `--mo-ngoai-thu-muc`, vì có thể trỏ sang ổ mạng.
- Không tắt tiến trình Excel của người dùng. Công cụ tự mở và tự đóng Excel riêng của nó.
