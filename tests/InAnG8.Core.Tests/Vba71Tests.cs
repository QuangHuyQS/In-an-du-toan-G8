using InAnG8.Core.Detect;
using InAnG8.Core.Plan;

namespace InAnG8.Core.Tests;

/// <summary>T012: các hàm thuần chuyển từ macro 7.1 + vùng in PrintPlan 1 HM trên 1 file golden.</summary>
public class Vba71Tests
{
    [Theory]
    [InlineData("#,##0.####;\\-#,##0.####", "#,##0;\\-#,##0")]
    [InlineData("#,##0.###", "#,##0")]
    [InlineData("#,##0.00", "")]          // lẻ bắt buộc → không đổi
    [InlineData("#,##0.#0", "")]
    [InlineData("#,##0", "")]             // không có phần lẻ
    [InlineData("#,##0.## \"đ\"", "")]    // có chuỗi
    public void NfDropHashDecimals(string nf, string expect) => Assert.Equal(expect, Vba71.NfDropHashDecimals(nf));

    [Theory]
    [InlineData("#,##0.####", 4)]
    [InlineData("#,##0.#0", 1)]
    [InlineData("#,##0", 0)]
    public void NfHashDecimals(string nf, int expect) => Assert.Equal(expect, Vba71.NfHashDecimals(nf));

    [Theory]
    [InlineData(12.0, 4, true)]
    [InlineData(12.00004, 4, true)]
    [InlineData(12.0001, 4, false)]
    [InlineData(2.5, 0, true)]
    public void RoundsToInteger(double x, int nd, bool expect) => Assert.Equal(expect, Vba71.RoundsToInteger(x, nd));

    [Fact]
    public void TongParseSel_BoTrung_BoHauTo_MacDinh()
    {
        Assert.Equal(new[] { 8, 1, 2 }, Vba71.TongParseSel("8, 1N;2D,1,99", "1", 8));
        Assert.Equal(new[] { 1, 3 }, Vba71.TongParseSel("  ", "1,3", 8));
    }

    [Fact]
    public void TongParseOri()
    {
        var o = Vba71.TongParseOri("1N, 4d,9N,x", 8);
        Assert.Equal(2, o[1]); Assert.Equal(1, o[4]); Assert.Equal(0, o[2]);
    }

    [Fact]
    public void ColL_ColN() { Assert.Equal("AA", Vba71.ColL(27)); Assert.Equal(16, Vba71.ColN("P")); }

    static string? Golden10()
    {
        var repo = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", ".."));
        var p = Path.Combine(repo, "tmp", "golden_in", "test5", "10. Hoan tra trung the - TBA - ĐM38.xls");
        return File.Exists(p) ? p : null;
    }

    /// <summary>Vùng in planner = vùng in 7.1 đã dàn (golden test5 / file 10). Không có tmp → bỏ qua.</summary>
    [Fact]
    public void VungIn_File10_KhopGolden71()
    {
        var p = Golden10();
        if (p == null) return;
        var (plan, msg) = new DuToanPlanner().Build(p, new PlanSettings());
        Assert.True(plan != null, msg);
        var pas = plan!.Steps.OfType<PageSetup>().Where(x => x.PrintArea != null).Select(x => x.PrintArea).ToList();
        Assert.Equal(new[] { "$A$1:$H$25", "$A$1:$K$81", "$A$1:$H$162", "$A$1:$P$86", "$A$1:$K$46" }.OrderBy(x => x),
                     pas.OrderBy(x => x));
    }

    [Fact]
    public void THKPLayout_GetLastData_File10()
    {
        var p = Golden10();
        if (p == null) return;
        var wb = DtWorkbook.Open(p);
        var ws = wb.FindSheet1(1)!;
        var (hdr, lastCol) = Vba71.THKPLayout(ws, 1, 30);
        Assert.Equal(6, hdr);
        Assert.Equal(8, lastCol);
        int lastData = Vba71.GetLastDataRow(ws, hdr, "H");
        int lastBorder = Vba71.GetLastRowWithBorder(ws, hdr, "H");
        Assert.True(lastData >= lastBorder && lastBorder >= hdr, $"data {lastData} border {lastBorder}");
    }
}
