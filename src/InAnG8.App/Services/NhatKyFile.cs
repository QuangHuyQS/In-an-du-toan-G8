using System;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading.Tasks;

namespace InAnG8.App.Services;

/// <summary>
/// INAN-F30: nhật ký ghi thẳng ra tệp từng dòng (%APPDATA%\InAnG8\nhat_ky\yyyyMMdd.log, giữ 14 ngày) – app hoặc cả máy sập
/// giữa chừng vẫn còn dòng cuối. Chỉ lưu trên máy, không gửi đi đâu.
/// </summary>
public static class NhatKyFile
{
    static readonly object Khoa = new();
    static string? _dir;
    public static string Dir => _dir ??= Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "InAnG8", "nhat_ky");
    static string Marker => Path.Combine(Dir, "dang_chay.txt");

    public static void Ghi(string s)
    {
        try
        {
            lock (Khoa)
            {
                Directory.CreateDirectory(Dir);
                using var f = new FileStream(Path.Combine(Dir, DateTime.Now.ToString("yyyyMMdd") + ".log"), FileMode.Append, FileAccess.Write, FileShare.ReadWrite);
                f.Write(Encoding.UTF8.GetBytes(DateTime.Now.ToString("HH:mm:ss.fff ") + s + Environment.NewLine));
                f.Flush(true);   // xuống đĩa ngay: máy treo / khởi động lại vẫn còn
            }
        }
        catch { }
    }

    /// <summary>Gọi một lần lúc mở app: ghi cấu hình, bắt mọi lỗi chưa xử lý, báo nếu lần trước tắt đột ngột.</summary>
    public static void BatDau(string cachVe)
    {
        AppDomain.CurrentDomain.UnhandledException += (_, e) => Ghi("!! LỖI LÀM SẬP APP: " + e.ExceptionObject);
        TaskScheduler.UnobservedTaskException += (_, e) => { Ghi("! Lỗi tác vụ nền: " + e.Exception); e.SetObserved(); };
        try
        {
            Directory.CreateDirectory(Dir);
            foreach (var f in Directory.GetFiles(Dir, "*.log").Where(f => File.GetLastWriteTime(f) < DateTime.Now.AddDays(-14))) File.Delete(f);
            if (File.Exists(Marker))
            {
                var p = File.ReadAllText(Marker).Split('|');
                if (!(int.TryParse(p[0], out var id) && DangChay(id))) Ghi("!! LẦN TRƯỚC TẮT ĐỘT NGỘT (mở lúc " + (p.Length > 1 ? p[1] : "?") + ") – app hoặc máy bị sập / tắt ngang");
            }
            File.WriteAllText(Marker, Environment.ProcessId + "|" + DateTime.Now.ToString("dd/MM/yyyy HH:mm:ss"));
        }
        catch { }
        Ghi($"===== MỞ APP {typeof(NhatKyFile).Assembly.GetName().Version} | {RuntimeInformation.OSDescription} | vẽ giao diện: {cachVe}");
    }

    public static void KetThuc()
    {
        Ghi("===== ĐÓNG APP");
        try { if (File.Exists(Marker) && File.ReadAllText(Marker).StartsWith(Environment.ProcessId + "|")) File.Delete(Marker); } catch { }
    }

    static bool DangChay(int id)
    {
        try { using var p = Process.GetProcessById(id); return p.ProcessName.StartsWith("InAnG8", StringComparison.OrdinalIgnoreCase); } catch { return false; }
    }
}
