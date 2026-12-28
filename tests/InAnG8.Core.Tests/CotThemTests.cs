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
}
