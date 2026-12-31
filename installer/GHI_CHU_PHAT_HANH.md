## In ấn dự toán G8 – bản 8

Bản viết lại hoàn toàn của In ấn G8 7.1: app riêng, không cần mở Excel bằng tay, không cần macro.

### Cài đặt
1. Tải **InAnG8_CaiDat_<phiên bản>.exe** bên dưới.
2. Chạy, bấm **Cài đặt**. Không cần quyền quản trị, không cần chọn gì thêm.
3. Mở từ biểu tượng **In ấn dự toán G8** trên Desktop. Video hướng dẫn (7 phút) nằm sẵn trong bộ cài, có lối tắt cạnh app (không cần tải riêng).

Gỡ: Settings → Apps → «In ấn dự toán G8 – bản 8».

### Có gì mới trong 8.26.1231 (so với 8.26.1228.5)
- **In bằng dòng lệnh**: thêm `inang8.exe` trong thư mục cài (xem file, in từng file / cả thư mục, in theo file tổng, soát PDF). Chạy `inang8` không tham số để xem cách dùng.
- **Hướng dẫn cho Claude Code**: tích ô «Chép hướng dẫn cho Claude Code» ở trang cuối bộ cài (chỉ hiện khi máy có Claude Code), mở phiên mới rồi nói «in thư mục dự toán này ra PDF».
- Sửa tiêu đề cột khối lượng phân khai còn bị cắt chữ khi in nhiều file liên tiếp bằng Excel.

### Sửa trong 8.26.1228.5 (so với 8.26.1228)
- **Không dùng card màn hình**: app và LibreOffice chạy ngầm vẽ bằng CPU, tránh lỗi driver làm nháy màn hình khi đang in.
- **Excel chạy ngầm bị sập** thì app báo rõ, các file sau vẫn in tiếp.
- **Nhật ký lỗi** lưu ra tệp trên máy: menu «?» → «Mở thư mục nhật ký lỗi».
- Cột «Mã hiệu công tác» không còn bị giãn rộng khi có chữ dài (kể cả viết dính liền) nằm lẫn trong cột.
- Tiêu đề cột khối lượng phân khai dài được in đủ chữ.
- In bằng Excel: không còn cắt mép trên ở ô tên công tác có dòng trống thừa và ở dòng rất cao.

### Có gì mới trong 8.26.1228 (so với 8.26.1208)
- **In khối lượng phân khai**: sheet Công trình có chèn thêm cột (vd khối lượng phân khai, khối lượng còn lại) thì app tự nhận và in kèm; có ô «Chỉ in bảng này» và «Ẩn cột Mã hiệu công tác».
- **Không mất chữ**: sau khi in, app soát từng ô trên PDF, ô nào bị cắt chữ thì giãn dòng và in lại.
- **Soát trước khi in**: báo tên dự án trống, ô lỗi `#REF!`, tổng cộng lệch, số thứ tự nhảy / trùng (chỉ báo, không chặn in).
- **Bảng khối lượng**: sheet Công trình ghi «BẢNG KHỐI LƯỢNG…» thay «BẢNG DỰ TOÁN…», ẩn con số ở dòng hạng mục (tắt được).
- **Ẩn dòng** Tên dự án / Tên công trình khi in.
- Hai ô tên dự án / công trình chung luôn trống khi mở app, không tự điền tên cũ.
- Video hướng dẫn trong bộ cài chưa có các phần mới này.

### Có gì mới so với 7.1
- Chạy được với **Microsoft Excel hoặc LibreOffice** (miễn phí). Máy không có Excel vẫn in được.
- **Xem trước** từng trang ngay trong app, thấy mép giấy, chọn khổ **A4 / A3**.
- Hai cách in như 7.1: theo file dự toán (nhiều file một lúc) và theo file tổng.
- Các khung kéo giãn được và nhớ bố cục, màn chào + phím tắt, nhật ký chạy, nút Dừng, báo lỗi rõ ràng.
- **Chống trang lẻ**: trang cuối của sheet chỉ 1–2 dòng thì tự co tỉ lệ in (không quá 10 %); 3–5 dòng thì ngắt trang sớm cho trang cuối đủ 6 dòng.
- **Tên trên bản in** (như 7.1): thanh trên cùng đổi tên Dự án / Công trình cho mọi file (cả tab file tổng), nút «Lệch tên» mở bảng các file ghi tên khác nhau; tab 1 ghi đè tên riêng từng file và đổi tên hạng mục ngay trên lưới. Chỉ đổi trên PDF, file gốc không đổi.
- Số hiện trong app và trên bản in luôn dạng Việt: dấu chấm chia nghìn, dấu phẩy thập phân (kể cả máy để dấu kiểu Mỹ).
- **Tách vùng ra cửa sổ riêng** (nút ⧉, như 7.1): vùng thao tác hoặc xem trước thành cửa sổ riêng, kéo to, đưa sang màn hình 2; nút « » / F6 F7 F8 thu gọn vùng, F9 tách xem trước; app nhớ vùng nào đang tách.
- **Lưu file Excel đã sửa khi in**: mỗi PDF kèm một bản Excel đúng như lúc in (đã đổi tên, đã dàn trang), chọn được nơi lưu; file gốc không đổi.
- Nhanh hơn: bộ file tổng 103 mục chạy khoảng 11 phút (7.1: khoảng 15 phút).

### Lưu ý
- Kết quả khớp 7.1 trên các bộ thử (cùng chữ; số trang chỉ khác ở các sheet được chống trang lẻ). Riêng khi in qua LibreOffice có thể lệch ±1–2 trang ở vài file vì cách tính chiều cao dòng khác Excel.
- Cần Windows 10/11 64-bit.

### Bản quyền
Bản quyền © 2026 Nguyễn Quang Huy – ĐT 0969087360. Giữ toàn quyền (xem LICENSE.txt trong thư mục cài). «G8» là tên phần mềm dự toán của đơn vị khác; phần mềm này chỉ in hồ sơ do G8 lập.
