namespace InAnG8.Core.Plan;

/// <summary>Máy in nền (Excel / LibreOffice). 1 lệnh Print = 1 file nguồn → các PDF trong plan. Dispose phải tắt hẳn tiến trình nền.</summary>
public interface IPrintHost : IDisposable
{
    string Name { get; }
    HostResult Print(PrintPlan plan, PrintOptions? opt = null, CancellationToken ct = default);
}

/// <summary>DumpLaidOut: sau mỗi PDF lưu thêm bản chép đã dàn trang "&lt;pdf&gt;.laidout&lt;ext&gt;" (để so với golden 7.1).</summary>
public sealed record PrintOptions(bool DumpLaidOut = false);

public sealed record HostResult(bool Ok, IReadOnlyList<string> Pdfs, IReadOnlyList<string> Warnings, string? UserMessage, TimeSpan Elapsed);

/// <summary>Quy ước chung cho dòng cảnh báo host trả về.</summary>
public static class HostLog
{
    /// <summary>
    /// Dòng nhật ký xử lý ô ### (HashLogAdd / API_HashLog của 7.1): "<c>###|</c>&lt;tên sổ&gt; | &lt;sheet&gt; | &lt;việc đã làm&gt;"
    /// nằm lẫn trong <see cref="HostResult.Warnings"/>.
    /// </summary>
    public const string HashPrefix = "###|";
}
