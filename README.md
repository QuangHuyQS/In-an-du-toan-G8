# Phần mềm In ấn dự toán G8 – bản 8

Xuất PDF từ file Excel dự toán G8: in từng file / cả thư mục, hoặc **in theo file tổng hợp**
(đi theo link trong file tổng tới từng file dự toán chi tiết, tách theo hạng mục, đúng thứ tự file tổng).

Bản 8 viết lại hoàn toàn bản 7.1: app riêng, không cần mở Excel bằng tay, không cần macro; in được bằng
**Microsoft Excel hoặc LibreOffice** (miễn phí).

## Tải và cài

1. **[⬇ Tải bộ cài InAnG8_CaiDat_8.26.1231.exe](https://github.com/QuangHuyQS/In-an-du-toan-G8/releases/download/v8.26.1231/InAnG8_CaiDat_8.26.1231.exe)** (56,2 MB).
   Releases không phải thư mục trong cây mã: trên trang repo nó nằm ở **cột bên phải** (mục «Releases»),
   hoặc mở thẳng [trang phát hành](https://github.com/QuangHuyQS/In-an-du-toan-G8/releases/latest).
2. Chạy, bấm **Cài đặt**. Không cần quyền quản trị, không cần chọn gì thêm.
3. Mở từ biểu tượng **In ấn dự toán G8** trên Desktop. Video hướng dẫn (7 phút) nằm sẵn trong bộ cài: lối tắt
   «Video hướng dẫn In ấn G8» trên Desktop, hoặc nút «?» trong app.

Gỡ: Settings → Apps → «In ấn dự toán G8 – bản 8».

Yêu cầu: Windows 10/11 64-bit, có Microsoft Excel hoặc LibreOffice (máy chưa có thì app hướng dẫn cài LibreOffice).

## Có gì so với 7.1

- In qua **Excel hoặc LibreOffice**; máy không có Excel vẫn in được.
- **Xem trước** từng trang ngay trong app, thấy mép giấy; khổ **A4 / A3**.
- Hai cách in như 7.1: theo file dự toán (nhiều file một lúc) và theo file tổng; chọn sheet, thứ tự, hướng in riêng từng mục.
- **Tên trên bản in** (như 7.1): đổi tên Dự án / Công trình cho mọi file, bảng file lệch tên, ghi đè riêng từng file,
  đổi tên hạng mục. Chỉ đổi trên PDF, không sửa file gốc.
- **Chống trang lẻ**: trang cuối chỉ 1–2 dòng thì co tỉ lệ in (≤ 10 %); 3–5 dòng thì ngắt trang sớm cho trang cuối đủ 6 dòng.
- Số luôn dạng Việt (dấu chấm chia nghìn, dấu phẩy thập phân), kể cả máy để dấu kiểu Mỹ.
- **Tách vùng ra cửa sổ riêng** (nút ⧉, như 7.1): vùng thao tác hoặc xem trước thành cửa sổ riêng, kéo to, đưa sang màn hình 2; nút « » / F6 F7 F8 thu gọn vùng, F9 tách xem trước; app nhớ vùng nào đang tách.
- **In khối lượng phân khai**: sheet Công trình có chèn thêm cột (vd khối lượng phân khai, khối lượng còn lại) thì app tự nhận và in kèm; có ô «Chỉ in bảng này» và «Ẩn cột Mã hiệu công tác».
- **Không mất chữ**: sau khi in, app soát từng ô trên PDF, ô nào bị cắt chữ thì giãn dòng và in lại.
- **Soát trước khi in**: báo tên dự án trống, ô lỗi `#REF!`, tổng cộng lệch, số thứ tự nhảy / trùng (chỉ báo, không chặn in).
- **Bảng khối lượng**: sheet Công trình ghi «BẢNG KHỐI LƯỢNG…» thay «BẢNG DỰ TOÁN…», ẩn con số ở dòng hạng mục (tắt được).
- **Ẩn dòng** Tên dự án / Tên công trình khi in.
- **Lưu file Excel đã sửa khi in**: mỗi PDF kèm một bản Excel đúng như lúc in (đã đổi tên, đã dàn trang), chọn được nơi lưu; file gốc không đổi.
- **In bằng dòng lệnh** `inang8.exe` (nằm trong thư mục cài), kèm hướng dẫn cho **Claude Code**: tích ô «Chép hướng dẫn cho Claude Code» ở trang cuối bộ cài, rồi nói với Claude «in thư mục dự toán này ra PDF».
- Các vùng kéo giãn được và nhớ bố cục; màn chào, phím tắt, nhật ký, nút Dừng.

## Mã nguồn

.NET 10 + Avalonia 12 (`InAnG8.slnx`):

| Thư mục | Nội dung |
|---|---|
| `src/InAnG8.Core` | Đọc file dự toán / file tổng (NPOI), lập kế hoạch in theo đúng luật 7.1 |
| `src/InAnG8.Hosts.Excel` | In qua Excel chạy ngầm (COM) |
| `src/InAnG8.Hosts.Libre` | In qua LibreOffice (UNO, `py/inan_lo.py`), phông `InAnG8 Narrow` (OFL) |
| `src/InAnG8.Preview` | Xem trước PDF |
| `src/InAnG8.App` | Giao diện |
| `src/InAnG8.Lenh` | Công cụ dòng lệnh `inang8.exe` và hướng dẫn cho Claude Code |
| `tests/`, `tools/golden/` | Đối chiếu kết quả in (cần bộ file thử riêng, không kèm trong repo) |
| `installer/` | Đóng gói bộ cài (Inno Setup): `installer\dong_goi.ps1` |
| `docs/lech_co_chu_y.md` | Các chỗ lệch có chủ ý so với 7.1 |

Build: `dotnet build InAnG8.slnx` (cần .NET SDK 10).

## Bản quyền

Bản quyền © 2026 Nguyễn Quang Huy – ĐT 0969087360. Giữ toàn quyền – xem [LICENSE.txt](LICENSE.txt).
Được dùng miễn phí để in hồ sơ dự toán; mã nguồn công khai để xem, **không** được sao chép, sửa đổi, bán lại khi chưa có văn bản đồng ý.
Thư viện bên thứ ba theo giấy phép riêng (danh sách trong thư mục `Licenses` của bản cài).

«G8» là tên phần mềm dự toán của đơn vị khác; phần mềm này chỉ in hồ sơ do G8 lập và không do đơn vị đó phát hành.
