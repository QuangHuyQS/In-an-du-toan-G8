using InAnG8.Core.Detect;
using InAnG8.Core.Plan;
using NPOI.HSSF.UserModel;
using NPOI.SS.UserModel;
using NPOI.SS.Util;

namespace InAnG8.Core.Tests;

/// <summary>INAN-F28: cột chèn thêm (khối lượng phân khai) ở sheet Công trình.</summary>
public class CotThemTests
{
    static void O(ISheet ws, int r, int c, string v) => (ws.GetRow(r - 1) ?? ws.CreateRow(r - 1)).GetCell(c - 1, MissingCellPolicy.CREATE_NULL_AS_BLANK).SetCellValue(v);

    /// <summary><paramref name="them"/>: tiêu đề các cột chèn từ Q; sau đó là «Đơn giá (đ)».</summary>
    static HSSFWorkbook Wb(params string[] them)
    {
        var wb = new HSSFWorkbook(); var ws = wb.CreateSheet("Công trình");
        O(ws, 1, 1, "BẢNG DỰ TOÁN HẠNG MỤC CÔNG TRÌNH");
        O(ws, 4, 1, "STT"); O(ws, 4, 5, "Mã hiệu"); O(ws, 4, 6, "Danh mục công tác/ Diễn giải KL"); O(ws, 4, 16, "Khối lượng");
        for (int i = 0; i < them.Length; i++)
        {
            O(ws, 4, 17 + i, them[i]);
            if (them[i].Length > 0) ws.AddMergedRegion(new CellRangeAddress(3, 4, 16 + i, 16 + i));
        }
        O(ws, 4, 17 + them.Length, "Đơn giá (đ)"); O(ws, 5, 17 + them.Length, "Vật liệu");
        return wb;
    }

    static List<int> Hien(ISheet ws, PlanSettings s)
    {
        var p = Path.Combine(Path.GetTempPath(), "inan_f28_" + Guid.NewGuid().ToString("N") + ".xls");
        using (var fs = File.Create(p)) ws.Workbook.Write(fs);
        try
        {
            var m = new PlanModel(DtWorkbook.Open(p)); m.Sink = new List<PlanOp>();
            CtCot.AnHien(m, m.Sheets[0], s, "test");
            return Enumerable.Range(1, 39).Where(c => !m.Sheets[0].IsColumnHidden(c - 1)).ToList();
        }
        finally { File.Delete(p); }
    }

    [Fact]
    public void FileThuong_KhongCoCotThem()
    {
        var ws = Wb().GetSheetAt(0);
        Assert.Empty(CtCot.Them(ws));
        Assert.Equal(16, CtCot.CotCuoi(ws, new PlanSettings { CotThemCT = true }));
    }

    [Fact]
    public void NhanCotGiuaKhoiLuongVaDonGia()
    {
        var ws = Wb("Khối lượng\nphân khai", "Khối lượng còn lại ").GetSheetAt(0);
        Assert.Equal(new[] { (17, "Khối lượng phân khai"), (18, "Khối lượng còn lại") }, CtCot.Them(ws));
        Assert.Equal(18, CtCot.CotCuoi(ws, new PlanSettings { CotThemCT = true }));
        Assert.Equal(16, CtCot.CotCuoi(ws, new PlanSettings()));
    }

    [Fact]
    public void BoCotAn_VaCotKhongTieuDe()
    {
        var ws = Wb("Đợt 1", "", "Đợt 2").GetSheetAt(0); ws.SetColumnHidden(16, true);
        Assert.Equal(new[] { (19, "Đợt 2") }, CtCot.Them(ws));
    }

    [Fact]
    public void KhongThayDonGia_KhongDoan()
    {
        var ws = Wb("Đợt 1").GetSheetAt(0); O(ws, 4, 18, "Ghi chú");
        Assert.Empty(CtCot.Them(ws));
    }

    [Fact]
    public void AnHienCot()
    {
        var ws = Wb("Đợt 1", "Đợt 2").GetSheetAt(0);
        var goc = new[] { 1, 5, 6, 7, 8, 9, 10, 11, 12, 15, 16 };
        Assert.Equal(goc, Hien(ws, new PlanSettings()));
        Assert.Equal(goc.Concat(new[] { 17, 18 }), Hien(ws, new PlanSettings { CotThemCT = true }));
        Assert.Equal(goc.Where(c => c != 5).Concat(new[] { 17, 18 }), Hien(ws, new PlanSettings { CotThemCT = true, AnMaHieuCT = true }));
    }

    // ---- INAN-F31 ----
    static List<PlanOp> Thu(Action<ISheet> sua, PlanSettings? s = null)
    {
        var ws = Wb().GetSheetAt(0); ws.SetColumnWidth(4, 45 * 256); O(ws, 8, 5, "AF.61110"); O(ws, 9, 5, "CBG T5/2026-Tr189"); sua(ws);
        var p = Path.Combine(Path.GetTempPath(), "inan_f31_" + Guid.NewGuid().ToString("N") + ".xls");
        using (var fs = File.Create(p)) ws.Workbook.Write(fs);
        try
        {
            var m = new PlanModel(DtWorkbook.Open(p)); var ops = new List<PlanOp>(); m.Sink = ops;
            var l = CtCot.ThuCotMa(m, m.Sheets[0], s ?? new PlanSettings()); CtCot.GianDongMa(m, m.Sheets[0], l, (1, 1, 50, 16));
            return ops;
        }
        finally { File.Delete(p); }
    }

    [Fact] public void MaThuong_KhongPhatThaoTac() => Assert.Empty(Thu(ws => ws.SetColumnWidth(4, 14 * 256)));

    [Fact]
    public void CotMaRongSan_VeDoRongThuong() => Assert.Equal(13, Assert.IsType<SetColWidth>(Assert.Single(Thu(_ => { }))).Width);

    [Fact]
    public void ChuDaiTrongCotMa_XuongDong_ThuCot()
    {
        var ops = Thu(ws => O(ws, 20, 5, "Ghi chú dài nằm lẫn trong cột mã hiệu"));
        Assert.True(Assert.Single(ops.OfType<SetAlign>()).Wrap);
        Assert.Equal(18, Assert.Single(ops.OfType<SetColWidth>()).Width);
        Assert.Equal("20:20", Assert.Single(ops.OfType<HostAutoFitRows>()).Rows);
    }

    [Fact]
    public void ChuDaiDinhLien_CotVanThuong() =>   // ô thật 28/12: 37 ký tự không dấu cách; 18 = mã 17 ký tự không xuống dòng ở O9 + 1
        Assert.Equal(18, Assert.Single(Thu(ws => O(ws, 20, 5, "Th.amkhảoCBGtỉnhTháiNguyêntháng2/2025")).OfType<SetColWidth>()).Width);

    [Fact]
    public void AnCotMa_ThiThoi() => Assert.Empty(Thu(ws => O(ws, 20, 5, "Ghi chú dài nằm lẫn trong cột mã hiệu"), new PlanSettings { AnMaHieuCT = true }));

    [Fact]
    public void TieuDeP_Dai_GiuDoRong()
    {
        var ws = Wb().GetSheetAt(0); Assert.False(CtCot.GiuRongP(ws, 16)); Assert.True(CtCot.GiuRongP(ws, 18));
        O(ws, 4, 16, "Khối lượng thẩm định TKKT ngày 9/7/2026"); Assert.True(CtCot.GiuRongP(ws, 16));
    }

    // ---- INAN-F32 ----
    [Theory]
    [InlineData("Khối lượng", 80, 1)]
    [InlineData("Khối lượng", 45, 2)]
    [InlineData("Khối lượng phân khai theo thi công TKKT ngày 9/7/2026", 58, 6)]
    public void SoDongTieuDe(string t, double w, int n) => Assert.InRange(CtCot.SoDong(t, w, 11), n, n + 1);
}
