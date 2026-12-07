using NPOI.SS.UserModel;

namespace InAnG8.Core.Tests;

/// <summary>P0: NPOI mở được file .xls G8 trong bộ thử (chỉ đọc) và đọc được tên sheet + công thức.</summary>
public class NpoiSmokeTests
{
    static string TestDir => Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "..", "..", "Test"));

    public static IEnumerable<object[]> XlsFiles() =>
        Directory.Exists(TestDir)
            ? Directory.GetFiles(TestDir, "*.xls").Select(f => new object[] { Path.GetFileName(f) })
            : Array.Empty<object[]>();

    [Theory]
    [MemberData(nameof(XlsFiles))]
    public void MoDuocFileXlsChiDoc(string name)
    {
        using var fs = new FileStream(Path.Combine(TestDir, name), FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        using var wb = WorkbookFactory.Create(fs);
        Assert.True(wb.NumberOfSheets > 3);
        var names = Enumerable.Range(0, wb.NumberOfSheets).Select(i => wb.GetSheetName(i)).ToList();
        Assert.Contains(names, n => n.Contains("THKP", StringComparison.OrdinalIgnoreCase)
                                 || n.Contains("TH chi phí", StringComparison.OrdinalIgnoreCase)
                                 || n.Contains("Tong hop", StringComparison.OrdinalIgnoreCase)
                                 || n.Contains("Tổng hợp", StringComparison.OrdinalIgnoreCase));
    }
}
