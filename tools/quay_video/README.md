# Quay video hướng dẫn (chạy ngầm, không đụng màn hình)

App chạy bằng Avalonia Headless, bấm / kéo chuột thật vào nút và thanh chia vùng, in thật bằng Excel chạy ngầm, chụp từng khung → `ghep_video.py` thêm phụ đề, ô khoanh, con trỏ.

```
dotnet run --project tools\quay_video -- <thư mục khung> tmp\golden_in\test5 <file tổng thử.xlsx> tmp\video_pdf
py -I tools\quay_video\ghep_video.py <thư mục khung> tmp\video\Huong_dan_InAnG8_P1.mp4
```
