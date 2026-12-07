using System.Text;

namespace InAnG8.Core.Detect;

/// <summary>
/// Chuẩn hóa chữ tiếng Việt – chép đúng hai hàm của macro 7.1:
/// <list type="bullet">
/// <item><see cref="NormLower"/> = <c>NormalizeVietnamese</c> (hệ 1 HM, 8 sheet): bỏ dấu → chữ thường, dấu câu → khoảng trắng.</item>
/// <item><see cref="NormUp"/> = <c>NormUp2</c> (hệ nhiều HM, 6 sheet): viết HOA rồi bỏ dấu, giữ dấu câu.</item>
/// </list>
/// Hai bảng bỏ dấu KHÁC nhau (bảng của NormUp2 chỉ có chữ HOA, thiếu vài ký tự) – giữ nguyên khác biệt đó.
/// </summary>
public static class VnText
{
    // ---------- NormalizeVietnamese ----------
    static readonly Dictionary<char, char> LowerMap = BuildLowerMap();

    static Dictionary<char, char> BuildLowerMap()
    {
        var m = new Dictionary<char, char>();
        void Add(char rep, params int[] codes) { foreach (var c in codes) m[(char)c] = rep; }
        Add('a', 224, 225, 7843, 227, 7841, 226, 7847, 7845, 7849, 7851, 7853, 259, 7857, 7855, 7859, 7861, 7863,
                 192, 193, 7842, 195, 7840, 194, 7846, 7844, 7848, 7850, 7852, 258, 7856, 7854, 7858, 7860, 7862);
        Add('e', 232, 233, 7867, 7869, 7865, 234, 7873, 7871, 7875, 7877, 7879,
                 200, 201, 7866, 7868, 7864, 202, 7872, 7870, 7874, 7876, 7878);
        Add('i', 236, 237, 7881, 297, 7883, 204, 205, 7880, 296, 7882);
        Add('o', 242, 243, 7887, 245, 7885, 244, 7891, 7889, 7893, 7895, 7897, 417, 7901, 7899, 7903, 7905, 7907,
                 210, 211, 7886, 213, 7884, 212, 7890, 7888, 7892, 7894, 7896, 416, 7900, 7898, 7902, 7904, 7906);
        Add('u', 249, 250, 7911, 361, 7909, 432, 7915, 7913, 7917, 7919, 7921,
                 217, 218, 7910, 360, 7908, 431, 7914, 7912, 7916, 7918, 7920);
        Add('y', 7923, 253, 7927, 7929, 7925, 7922, 221, 7926, 7928, 7924);
        Add('d', 273, 272);
        return m;
    }

    const string PunctToSpace = ":;,.!?-_()[]{}/\\\"*#";

    /// <summary>VBA <c>NormalizeVietnamese</c>: tab/xuống dòng → cách; bỏ dấu; chữ thường; dấu câu → cách; gom cách; Trim.</summary>
    public static string NormLower(string? txt)
    {
        if (string.IsNullOrEmpty(txt)) return "";
        var sb = new StringBuilder(txt.Length);
        foreach (var ch0 in txt)
        {
            var ch = ch0;
            if (ch == '\t' || ch == '\n' || ch == '\r') ch = ' ';
            else if (LowerMap.TryGetValue(ch, out var r)) ch = r;
            sb.Append(ch);
        }
        var s = sb.ToString().ToLowerInvariant();   // LCase
        sb.Clear();
        foreach (var ch in s) sb.Append(PunctToSpace.IndexOf(ch) >= 0 ? ' ' : ch);
        return CollapseSpaces(sb.ToString());
    }

    // ---------- NormUp2 ----------
    static readonly char[] UpMap = BuildUpMap();

    static char[] BuildUpMap()
    {
        var m = new char[65536];
        void Set(char rep, params int[] codes) { foreach (var c in codes) m[c] = rep; }
        Set('A', 0xC0, 0xC1, 0xC2, 0xC3, 0x102, 0x1EA0, 0x1EA2, 0x1EA4, 0x1EA6, 0x1EA8,
                 0x1EAA, 0x1EAC, 0x1EAE, 0x1EB0, 0x1EB2, 0x1EB4, 0x1EB6);
        Set('E', 0xC8, 0xC9, 0xCA, 0x1EB8, 0x1EBA, 0x1EBC, 0x1EBE, 0x1EC0, 0x1EC2, 0x1EC4, 0x1EC6);
        Set('I', 0xCC, 0xCD, 0x128, 0x1EC8, 0x1ECA);
        Set('O', 0xD2, 0xD3, 0xD4, 0xD5, 0x1A0, 0x1ECC, 0x1ECE, 0x1ED0, 0x1ED2, 0x1ED4,
                 0x1ED6, 0x1ED8, 0x1EDA, 0x1EDC, 0x1EDE, 0x1EE0, 0x1EE2);
        Set('U', 0xD9, 0xDA, 0x168, 0x1AF, 0x1EE4, 0x1EE6, 0x1EE8, 0x1EEA, 0x1EEC, 0x1EEE, 0x1EF0);
        Set('Y', 0xDD, 0x1EF2, 0x1EF4, 0x1EF6, 0x1EF8);
        m[0x110] = 'D';
        return m;
    }

    /// <summary>VBA <c>NormUp2</c>: UCase; bỏ dấu chữ HOA theo bảng; gom cách; Trim (không đổi tab/xuống dòng, giữ dấu câu).</summary>
    public static string NormUp(string? txt)
    {
        if (string.IsNullOrEmpty(txt)) return "";
        var s = txt.ToUpperInvariant();   // UCase$
        var sb = new StringBuilder(s.Length);
        foreach (var ch in s)
        {
            var r = UpMap[ch];
            sb.Append(r != '\0' ? r : ch);
        }
        return CollapseSpaces(sb.ToString());
    }

    /// <summary>Gom "  " → " " rồi Trim kiểu VBA (chỉ bỏ dấu cách ASCII 32).</summary>
    static string CollapseSpaces(string s)
    {
        while (s.Contains("  ")) s = s.Replace("  ", " ");
        return VbTrim(s);
    }

    /// <summary>VBA <c>Trim</c>: chỉ bỏ dấu cách (ASCII 32) hai đầu, không bỏ tab / NBSP.</summary>
    public static string VbTrim(string? s) => (s ?? "").Trim(' ');

    /// <summary>VBA <c>Left$(s, n)</c>.</summary>
    public static string Left(string s, int n) => s.Length <= n ? s : s[..n];

    /// <summary>VBA <c>InStr(s, sub) &gt; 0</c> – so sánh nhị phân (module không có Option Compare Text).</summary>
    public static bool Has(string s, string sub) => s.Contains(sub, StringComparison.Ordinal);
}
