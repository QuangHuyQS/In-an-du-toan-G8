using InAnG8.Core.Detect;
using InAnG8.Core.Plan;

namespace InAnG8.Core.Tests;

/// <summary>T014: các hàm thuần nhánh nhiều HM (ScanBlocks, ClassifyBlockKind, PhysBlockForHm…) + PrintPlan nhiều HM trên 1 file golden.</summary>
public class Blocks71Tests
{
    [Theory]
    [InlineData("HANG MUC: NHA BAO VE", true)]
    [InlineData("TEN HANG MUC : NHA BAO VE", true)]
    [InlineData("CAP DIEN MAT TROI - LAP DAT THIET BI", true)]
    [InlineData("CAP DIEN MAT TROI - XAY DUNG", true)]
    [InlineData("TEN CONG TRINH: NHA - XAY DUNG", false)]
    [InlineData("BANG TONG HOP DU TOAN - XAY DUNG", false)]
    [InlineData("HANG MUC XAY DUNG", false)]
    public void IsHangMucLine(string up, bool expect) => Assert.Equal(expect, Blocks71.IsHangMucLine(up));

    [Fact]
    public void NormHmName_BoTienTo_GopCach()
    {
        Assert.Equal("TRAM XLNT NHA DE XE", Blocks71.NormHmName("Hạng mục:  Trạm XLNT - nhà để xe"));
        Assert.Equal("A B", Blocks71.NormHmName(" a,b "));
    }

    [Fact]
    public void HmSuffix_TheoLoai_TheoTen()
    {
        Assert.Equal("_HM1 Lắp đặt", Blocks71.HmSuffix("CẤP ĐIỆN - LẮP ĐẶT THIẾT BỊ", "", 1, false));
        Assert.Equal("_HM2 Xây dựng", Blocks71.HmSuffix("CẤP ĐIỆN - XÂY DỰNG", "", 2, false));
        Assert.Equal("_HM3", Blocks71.HmSuffix("THU HỒI", "", 3, false));
        Assert.Equal("-Nhà A B", Blocks71.HmSuffix("X", "Nhà A/B", 1, true));
        Assert.Equal("-HM2", Blocks71.HmSuffix("  ", "", 2, true));
    }

    static string? Golden1d()
    {
        var repo = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", ".."));
        var p = Path.Combine(repo, "tmp", "golden_in", "test5", "1d. Cap dien moi - TBA - TT36.xls");
        return File.Exists(p) ? p : null;
    }

    /// <summary>ScanBlocks / ClassifyBlockKind / PhysBlockForHm trên file 1d (2 HM: lắp đặt, xây dựng). Không có tmp → bỏ qua.</summary>
    [Fact]
    public void ScanBlocks_File1d()
    {
        var p = Golden1d();
        if (p == null) return;
        var dt = DtWorkbook.Open(p);
        var names = dt.DetectHangMucBlocks();
        Assert.Equal(2, names.Count);
        foreach (var idx in new[] { 1, 2, 3, 4 })
        {
            var ws = dt.FindSheet2(idx)!;
            var bk = Blocks71.ScanBlocks(ws, idx);
            Assert.Equal(2, bk.Count);
            Assert.True(bk[0].Bottom == bk[1].Top - 1, $"sheet {idx}: khối liền nhau");
            for (int hm = 1; hm <= 2; hm++)
                Assert.Equal(hm, Blocks71.PhysBlockForHm(ws, idx, hm, names[hm - 1], DtWorkbook.KindFromName(names[hm - 1]), 2));
        }
        // THKP: khối 1 "… LẮP ĐẶT THEO TT36" không có "THIET BI" → loại rỗng (đúng 7.1); khối 2 "… XÂY DỰNG …" → XD.
        // Đầu khối HM2 = đầu vùng in 7.1 (THKP A27, ĐGCT A94).
        string Desc(int i) => string.Join(",", Blocks71.ScanBlocks(dt.FindSheet2(i)!, i).Select(b => $"{b.Kind}@{b.Top}-{b.Bottom}"));
        Assert.Equal("@1-26,XD@27-50", Desc(1));
        Assert.StartsWith("@1-60,@61-", Desc(2));
        Assert.StartsWith("@1-93,@94-", Desc(3));
        Assert.Equal("XD", Blocks71.ClassifyBlockKind(dt.FindSheet2(1)!, 27, 50));
    }

    /// <summary>PrintPlan nhiều HM: đủ PDF, đúng tên, vùng in = vùng in 7.1 đã dàn (golden test5 / file 1d).</summary>
    [Fact]
    public void PrintPlan_File1d_KhopGolden71()
    {
        var p = Golden1d();
        if (p == null) return;
        var s = new PlanSettings { Sel1 = "8,1,2,3,4,5", SelN = "6,1,2,3,4,5", CustN = "6,1,2,3,4;1,2,3,4,5", OutFolder = "C:\\out" };
        var (plan, msg) = new DuToanPlanner().Build(p, s);
        Assert.True(plan != null, msg);
        Assert.Equal(new[] { "1d. Cap dien moi - TBA - TT36_HM1 Lắp đặt.pdf", "1d. Cap dien moi - TBA - TT36_HM2 Xây dựng.pdf" },
                     plan!.Pdfs.Select(j => Path.GetFileName(j.Output)).ToArray());
        Assert.Equal(5, plan.Pdfs[0].Sheets.Count);
        string Pa(int k, string sheet) => plan.Pdfs[k].Steps.OfType<PageSetup>().First(x => x.Sheet == sheet).PrintArea!;
        Assert.Equal("$A$1:$J$266", Pa(0, "TH chi phí TB"));
        Assert.Equal("$A$61:$K$132", Pa(1, "Giá tổng hợp"));
        Assert.Equal("$A$1:$P$145", Pa(1, "Công trình"));
        Assert.Equal("$A$1:$K$36", Pa(1, "Giá tháng"));
        Assert.Equal("TH chi phí TB", plan.Pdfs[0].Sheets[0]);   // thứ tự riêng HM1: 6,1,2,3,4
    }
}
