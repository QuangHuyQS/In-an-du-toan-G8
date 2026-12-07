using System.Globalization;
using System.Text.RegularExpressions;
using NPOI.SS.UserModel;

namespace InAnG8.Core.Tong;

/// <summary>
/// Dấu phân cách số. 7.1 dùng HAI bộ khác nhau:
/// <list type="bullet">
/// <item><c>Range.Text</c> theo dấu phân cách của EXCEL (máy golden: nghìn ".", thập phân ",") → "647.387.303.078", "6,1".</item>
/// <item><c>Format$(v, "#,##0")</c> của VBA theo locale HỆ THỐNG (máy golden: nghìn ",") → "647,387,303,078".</item>
/// </list>
/// Mặc định = máy chạy golden 7.1. !! Máy người dùng khác cài đặt thì 7.1 ra chữ khác – bản 8 cho đặt lại.
/// </summary>
public sealed record TongLocale(string ExcelGroup, string ExcelDecimal, string VbaGroup)
{
    public static readonly TongLocale Default = new(".", ",", ".");   // 05/12 người dùng: số luôn dạng Việt (. nghìn, , thập phân)
}

/// <summary>Hàm nhỏ chép từ 7.1 (chuỗi, đường dẫn, định dạng) dùng cho phần đọc file tổng.</summary>
public static class TongUtil
{
    /// <summary>VBA <c>GetFolder2</c>: phần thư mục có "\" (hoặc "/") cuối; không có → "".</summary>
    public static string GetFolder2(string p)
    {
        int i = p.LastIndexOf('\\');
        if (i < 0) i = p.LastIndexOf('/');
        return i >= 0 ? p[..(i + 1)] : "";
    }

    /// <summary>VBA <c>GetFileName2</c>.</summary>
    public static string GetFileName2(string p)
    {
        int i = p.LastIndexOf('\\');
        if (i < 0) i = p.LastIndexOf('/');
        return i >= 0 ? p[(i + 1)..] : p;
    }

    /// <summary>
    /// VBA <c>CleanName2</c> (chép riêng – bản trong <c>Plan/Blocks71</c> thuộc phần việc khác):
    /// bỏ ký tự cấm trong tên file, gom cách, cắt 60 ký tự.
    /// </summary>
    public static string CleanName2(string nm, string fallback)
    {
        var s = nm.Trim(' ');
        if (s.Length == 0) return fallback;
        foreach (var ch in new[] { "\\", "/", ":", "*", "?", "\"", "<", ">", "|", "\n", "\r", "\t" }) s = s.Replace(ch, " ");
        while (s.Contains("  ")) s = s.Replace("  ", " ");
        s = s.Trim(' ');
        if (s.Length > 60) s = s[..60];
        return s.Length == 0 ? fallback : s;
    }

    /// <summary>VBA <c>Format$(n, "00")</c> cho số nguyên không âm.</summary>
    public static string F00(int n) => n.ToString("00", CultureInfo.InvariantCulture);

    /// <summary>VBA <c>Trim$(Replace(Replace(s, vbLf, " "), vbCr, " "))</c>.</summary>
    public static string OneLine(string s) => s.Replace("\n", " ").Replace("\r", " ").Trim(' ');

    /// <summary>Chữ lỗi Excel theo mã lỗi.</summary>
    public static string ErrorText(byte code)
    {
        try { return FormulaError.ForInt(code).String; } catch { return "#VALUE!"; }
    }

    /// <summary>VBA <c>Format$(v, "#,##0")</c> với dấu nghìn của hệ thống (<see cref="TongLocale.VbaGroup"/>).</summary>
    public static string VbaFormatThousands(double v, TongLocale loc)
    {
        var s = Math.Round(v, MidpointRounding.AwayFromZero).ToString("#,##0", CultureInfo.InvariantCulture);
        return loc.VbaGroup == "," ? s : s.Replace(",", loc.VbaGroup);
    }

    /// <summary>
    /// Chữ hiển thị của ô số theo định dạng (xấp xỉ <c>Range.Text</c>): General → tối đa 10 chữ số có nghĩa;
    /// định dạng số thường (0, #,##0, 0.00…) → định dạng .NET tương đương; dấu phân cách đổi theo Excel.
    /// </summary>
    public static string FormatExcelNumber(double v, string fmt, TongLocale loc)
    {
        string s;
        var f = fmt ?? "";
        if (f.Length == 0 || f.Equals("General", StringComparison.OrdinalIgnoreCase))
        {
            s = GeneralNumber(v);
        }
        else
        {
            // Bỏ phần màu / điều kiện [..], ký tự thoát "\" và "_x" (khoảng trắng chừa chỗ), "*x" (lặp ký tự).
            var sec = f.Split(';');
            string use = sec[0];
            if (v < 0 && sec.Length > 1 && sec[1].Length > 0) { use = sec[1]; v = Math.Abs(v); }
            else if (v == 0 && sec.Length > 2 && sec[2].Length > 0) use = sec[2];
            use = Regex.Replace(use, @"\[[^\]]*\]", "");
            use = Regex.Replace(use, @"_.", "");
            use = Regex.Replace(use, @"\*.", "");
            if (!Regex.IsMatch(use, "[0#?]")) return GeneralNumber(v).Replace(".", loc.ExcelDecimal);
            try { s = v.ToString(use.Replace("?", "#"), CultureInfo.InvariantCulture); }
            catch { s = GeneralNumber(v); }
        }
        // đổi dấu: "," nghìn → tạm, "." thập phân → Excel
        return s.Replace(",", "\u0001").Replace(".", loc.ExcelDecimal).Replace("\u0001", loc.ExcelGroup);
    }

    static string GeneralNumber(double v)
    {
        if (v == Math.Floor(v) && Math.Abs(v) < 1e11) return v.ToString("0", CultureInfo.InvariantCulture);
        var s = v.ToString("G10", CultureInfo.InvariantCulture);
        if (s.Contains('E')) return s;
        return s;
    }

    /// <summary>VBA <c>IsNumeric</c> (xấp xỉ: số kiểu en-US, cho phép dấu nghìn, khoảng trắng, dấu +/-).</summary>
    public static bool VbaIsNumeric(string t)
    {
        var s = t.Trim();
        if (s.Length == 0) return false;
        return double.TryParse(s, NumberStyles.Float | NumberStyles.AllowThousands | NumberStyles.AllowCurrencySymbol,
            CultureInfo.InvariantCulture, out _);
    }

    /// <summary>VBA <c>TongIsPartHdr</c>: <c>a Like "[A-Z]" Or a Like "[A-Z].#"</c> (so sánh nhị phân).</summary>
    public static bool IsPartHdr(string a) =>
        (a.Length == 1 && a[0] >= 'A' && a[0] <= 'Z') ||
        (a.Length == 3 && a[0] >= 'A' && a[0] <= 'Z' && a[1] == '.' && a[2] >= '0' && a[2] <= '9');

    /// <summary>VBA <c>TongColNum</c>: "AB" → 28.</summary>
    public static int ColNum(string a)
    {
        int n = 0;
        foreach (var ch in a.ToUpperInvariant()) n = n * 26 + (ch - 64);
        return n;
    }

    /// <summary>VBA <c>TongStripStrings</c>: mọi ký tự trong chuỗi "..." (kể cả dấu ") → dấu cách.</summary>
    public static string StripStrings(string f)
    {
        var a = f.ToCharArray();
        bool inQ = false;
        for (int i = 0; i < a.Length; i++)
        {
            if (a[i] == '"') { inQ = !inQ; a[i] = ' '; }
            else if (inQ) a[i] = ' ';
        }
        return new string(a);
    }
}
