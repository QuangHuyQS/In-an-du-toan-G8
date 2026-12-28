using InAnG8.Core.Detect;
using InAnG8.Core.Plan;
using NPOI.HSSF.UserModel;

namespace InAnG8.Core.Tests;

/// <summary>INAN-F23: ẩn dòng tên dự án / công trình (cột A, nhãn trước dấu ":" như TongApplyNames).</summary>
public class AnDongTenTests
{
    static (PlanModel m, NPOI.SS.UserModel.ISheet ws) Make()
    {
        var wb = new HSSFWorkbook();
        var ws = wb.CreateSheet("THKP hạng mục");
        string[] a =
        {
            "BẢNG TỔNG HỢP KINH PHÍ",          // 1
            "Tên dự án: TÁI ĐỊNH CƯ",          // 2
            "Tên công trình: HẠ TẦNG KỸ THUẬT", // 3
            "Tên hạng mục: SAN NỀN",            // 4
            "Tư vấn lập dự án: ",               // 5 – không phải dòng tên
            "Dự án: TÁI ĐỊNH CƯ",              // 6
            "CÔNG TRÌNH : HẠ TẦNG",            // 7 – có dấu cách trước ":"
            "Loại, cấp công trình có cấp cao nhất: 2", // 8 – không phải
        };
        for (int i = 0; i < a.Length; i++) ws.CreateRow(i).CreateCell(0).SetCellValue(a[i]);
        ws.CreateRow(8).CreateCell(1).SetCellValue("Dự án: ở cột B");  // 9 – không phải cột A
        return (new PlanModel(new DtWorkbook(wb)), ws);
    }

    static int[] Hidden(NPOI.SS.UserModel.ISheet ws)
        => Enumerable.Range(1, 9).Where(r => ws.GetRow(r - 1)?.ZeroHeight == true).ToArray();

    [Fact]
    public void KhongTick_KhongAnGi()
    {
        var (m, ws) = Make();
        Proc71.TongHideNames(m, false, false);
        Assert.Empty(Hidden(ws));
        Assert.Empty(m.Sink);
    }

    [Fact]
    public void AnDuAn_ChiDongDuAn() { var (m, ws) = Make(); Proc71.TongHideNames(m, true, false); Assert.Equal(new[] { 2, 6 }, Hidden(ws)); }

    [Fact]
    public void AnCongTrinh_ChiDongCongTrinh() { var (m, ws) = Make(); Proc71.TongHideNames(m, false, true); Assert.Equal(new[] { 3, 7 }, Hidden(ws)); }

    [Fact]
    public void AnCaHai_GhiMotThaoTacChoHost()
    {
        var (m, ws) = Make();
        Proc71.TongHideNames(m, true, true);
        Assert.Equal(new[] { 2, 3, 6, 7 }, Hidden(ws));
        var op = Assert.Single(m.Sink.OfType<SetRowsHidden>());
        Assert.True(op.Hidden);
        Assert.Equal("TongHideNamesWs", op.From);
    }

    [Fact]
    public void DoiTenRoiAn_VanNhanDuocNhan()
    {
        var (m, ws) = Make();
        Proc71.TongApplyNames(m, "DỰ ÁN MỚI", "CÔNG TRÌNH MỚI");
        Assert.Equal("Tên dự án: DỰ ÁN MỚI", ws.GetRow(1).GetCell(0).StringCellValue);
        Proc71.TongHideNames(m, true, false);
        Assert.Equal(new[] { 2, 6 }, Hidden(ws));
    }
}
