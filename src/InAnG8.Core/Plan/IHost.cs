namespace InAnG8.Core.Plan;

/// <summary>Máy in nền (Excel / LibreOffice). 1 lệnh Print = 1 file nguồn → các PDF trong plan. Dispose phải tắt hẳn tiến trình nền.</summary>
public interface IPrintHost : IDisposable
{
    string Name { get; }
    HostResult Print(PrintPlan plan, PrintOptions? opt = null, CancellationToken ct = default);
}

/// <summary>DumpLaidOut: sau mỗi PDF lưu thêm bản chép đã dàn trang "&lt;pdf&gt;.laidout&lt;ext&gt;" (để so với golden 7.1).
/// SaveXls: sau mỗi PDF lưu bản chép file Excel đúng như lúc in ra PDF đó (đã đổi tên, đã dàn trang) – KHÔNG sửa file gốc;
/// SaveXlsDir: thư mục lưu ("" / null = thư mục con <see cref="XlsCopy.DefaultSubDir"/> cạnh PDF).</summary>
public sealed record PrintOptions(bool DumpLaidOut = false, bool SaveXls = false, string? SaveXlsDir = null);

/// <summary>Xls: các file Excel đã lưu theo <see cref="PrintOptions.SaveXls"/> (null = không lưu).</summary>
public sealed record HostResult(bool Ok, IReadOnlyList<string> Pdfs, IReadOnlyList<string> Warnings, string? UserMessage, TimeSpan Elapsed,
    IReadOnlyList<string>? Xls = null);

/// <summary>Đặt tên file Excel lưu kèm PDF khi in.</summary>
public static class XlsCopy
{
    public const string DefaultSubDir = "Excel khi in";

    /// <summary>"&lt;thư mục&gt;\&lt;tên PDF&gt;&lt;đuôi file gốc&gt;"; không bao giờ trùng file gốc (trùng → thêm "_khi in").</summary>
    public static string PathFor(string pdf, string source, string? dir)
    {
        var d = string.IsNullOrWhiteSpace(dir)
            ? Path.Combine(Path.GetDirectoryName(Path.GetFullPath(pdf)) ?? "", DefaultSubDir)
            : Path.GetFullPath(dir.Trim());
        var ext = Path.GetExtension(source);
        if (ext.Length == 0) ext = ".xls";
        var p = Path.Combine(d, Path.GetFileNameWithoutExtension(pdf) + ext);
        if (string.Equals(Path.GetFullPath(p), Path.GetFullPath(source), StringComparison.OrdinalIgnoreCase))
            p = Path.Combine(d, Path.GetFileNameWithoutExtension(pdf) + "_khi in" + ext);
        return p;
    }
}

/// <summary>Quy ước chung cho dòng cảnh báo host trả về.</summary>
public static class HostLog
{
    /// <summary>
    /// Dòng nhật ký xử lý ô ### (HashLogAdd / API_HashLog của 7.1): "<c>###|</c>&lt;tên sổ&gt; | &lt;sheet&gt; | &lt;việc đã làm&gt;"
    /// nằm lẫn trong <see cref="HostResult.Warnings"/>.
    /// </summary>
    public const string HashPrefix = "###|";

    /// <summary>INAN-F24: đầu dòng cảnh báo khi PDF vẫn còn ô bị cắt chữ sau khi đã giãn dòng.</summary>
    public const string ClipPrefix = "! CÒN CHỮ BỊ CẮT ";

    /// <summary>Soát PDF, trả dòng cảnh báo "! CÒN CHỮ BỊ CẮT &lt;pdf&gt;: trang 5 «…»" (null = không còn ô nào bị cắt).</summary>
    public static string? ClipWarning(string pdf, IReadOnlyList<ClippedCell> cells) => cells.Count == 0 ? null
        : ClipPrefix + Path.GetFileName(pdf) + ": " + string.Join("; ", cells.Take(20).Select(c => $"trang {c.Page} «{(c.Text.Length > 60 ? c.Text[..60] + "…" : c.Text).Trim()}»"))
          + (cells.Count > 20 ? $"; … ({cells.Count} ô)" : "");
}
