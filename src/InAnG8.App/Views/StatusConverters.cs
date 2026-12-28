using System;
using Avalonia.Data.Converters;

namespace InAnG8.App.Views;

/// <summary>Phân loại và gắn ký hiệu trạng thái (✓ / ! / ✗) dùng chung cho MainWindow, Tab1View và Tab2View.</summary>
public static class StatusConverters
{
    public static readonly FuncValueConverter<string?, string?> Kind = new(Classify);

    public static readonly FuncValueConverter<string?, string?> BadgeText = new(s =>
    {
        if (string.IsNullOrWhiteSpace(s)) return s;
        var kind = Classify(s);
        return kind switch
        {
            "ok" when !s.StartsWith("✓") => "✓ " + s,
            "warn" when !s.StartsWith("!") && !s.StartsWith("⚠") => "! " + s,
            "err" when !s.StartsWith("✗") => "✗ " + s,
            _ => s,
        };
    });

    public static readonly FuncValueConverter<string?, string?> LogKind = new(ClassifyLog);

    public static readonly FuncValueConverter<string?, string?> LogText = new(s =>
    {
        if (string.IsNullOrWhiteSpace(s)) return s;
        var kind = ClassifyLog(s);
        var sym = kind switch
        {
            "ok" => "✓ ",
            "warn" => "! ",
            "err" => "✗ ",
            _ => "",
        };
        if (sym.Length == 0) return s;

        if (s.Length >= 9 && s[2] == ':' && s[5] == ':' && s[8] == ' ')
        {
            var body = s[9..];
            if (body.StartsWith("✓") || body.StartsWith("!") || body.StartsWith("✗") || body.StartsWith("⚠")) return s;
            return s[..9] + sym + body;
        }
        return s;
    });

    static string Classify(string? s)
    {
        if (string.IsNullOrWhiteSpace(s)) return "";
        if (s.Contains("Lỗi", StringComparison.OrdinalIgnoreCase) ||
            s.Contains("Không tạo được", StringComparison.OrdinalIgnoreCase) ||
            s.Contains("Không thấy", StringComparison.OrdinalIgnoreCase))
            return "err";

        if (s.Contains("Đã dừng", StringComparison.OrdinalIgnoreCase) ||
            s.Contains("Không phải", StringComparison.OrdinalIgnoreCase) ||
            s.Contains("Không có", StringComparison.OrdinalIgnoreCase) ||
            s.Contains("bỏ qua", StringComparison.OrdinalIgnoreCase) ||
            s.Contains("Cảnh báo", StringComparison.OrdinalIgnoreCase) ||
            s.StartsWith("Cần xem", StringComparison.OrdinalIgnoreCase) ||
            s.Contains("chưa có", StringComparison.OrdinalIgnoreCase))
            return "warn";

        if (s.Contains("Đã xuất", StringComparison.OrdinalIgnoreCase) ||
            s.Contains("Hoàn tất", StringComparison.OrdinalIgnoreCase) ||
            s.Contains("Xem trước xong", StringComparison.OrdinalIgnoreCase) ||
            s.Contains("Quét xong", StringComparison.OrdinalIgnoreCase) ||
            s.Contains("Đã nhận diện", StringComparison.OrdinalIgnoreCase))
            return "ok";

        return "";
    }

    static string ClassifyLog(string? s)
    {
        if (string.IsNullOrWhiteSpace(s)) return "";
        if (s.Contains("LỖI", StringComparison.Ordinal) ||
            s.Contains("Xuất lỗi", StringComparison.OrdinalIgnoreCase) ||
            s.Contains("Không tạo được", StringComparison.OrdinalIgnoreCase))
            return "err";

        if (s.Contains("###", StringComparison.Ordinal) ||
            s.Contains("Bỏ qua", StringComparison.OrdinalIgnoreCase) ||
            s.Contains("Đã dừng", StringComparison.OrdinalIgnoreCase) ||
            s.Contains("⚠", StringComparison.Ordinal))
            return "warn";

        if (s.Contains("OK   ", StringComparison.Ordinal) ||
            s.Contains("Hoàn tất", StringComparison.OrdinalIgnoreCase) ||
            s.Contains("Xem trước xong", StringComparison.OrdinalIgnoreCase) ||
            s.Contains("Quét xong", StringComparison.OrdinalIgnoreCase))
            return "ok";

        return "";
    }
}
