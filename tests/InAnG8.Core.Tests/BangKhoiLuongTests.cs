using InAnG8.Core.Plan;

namespace InAnG8.Core.Tests;

/// <summary>INAN-F25: tiêu đề «BẢNG KHỐI LƯỢNG…» + ẩn số dòng HM ở sheet Công trình; INAN-F24: khóa so chữ PDF ↔ ô.</summary>
public class BangKhoiLuongTests
{
    static (PlanModel M, NPOI.SS.UserModel.ISheet Ws) Mo()
    {
        var p = Path.Combine(Path.GetTempPath(), "inan_f25_" + Guid.NewGuid().ToString("N") + ".xls");
        var wb = new NPOI.HSSF.UserModel.HSSFWorkbook();
        var ws = wb.CreateSheet("Công trình");
        void Ghi(int r, int c, object v)
        {
            var o = (ws.GetRow(r - 1) ?? ws.CreateRow(r - 1)).CreateCell(c - 1);
            if (v is double d) o.SetCellValue(d); else o.SetCellValue((string)v);
        }
        Ghi(1, 1, "BẢNG DỰ TOÁN HẠNG MỤC CÔNG TRÌNH");
        Ghi(6, 5, "HM"); Ghi(6, 6, "HẠNG MỤC: CỌC"); Ghi(6, 15, 3.0);
        Ghi(8, 5, "AC.1"); Ghi(8, 15, 2.9);
        Ghi(9, 5, "THM"); Ghi(9, 15, 7.0);
        Ghi(12, 1, "Bảng dự toán hạng mục công trình");
        Ghi(15, 5, "HM");                       // HM không có số
        using (var fs = File.Create(p)) wb.Write(fs);
        try { var m = new PlanModel(InAnG8.Core.Detect.DtWorkbook.Open(p)); return (m, m.Sheets[0]); }
        finally { try { File.Delete(p); } catch { } }
    }

    [Fact]
    public void DoiTieuDe_GiuKieuChu_KhongSuaMoHinh()
    {
        var (m, ws) = Mo(); var ops = new List<PlanOp>(); m.Sink = ops;
        Proc71.CtBangKhoiLuong(m, ws, true, false);
        Assert.Equal(new[] { ("A1", "BẢNG KHỐI LƯỢNG HẠNG MỤC CÔNG TRÌNH"), ("A12", "Bảng khối lượng hạng mục công trình") },
            ops.Cast<SetText>().Select(o => (o.Cell, o.Text)));
        Assert.Equal("BẢNG DỰ TOÁN HẠNG MỤC CÔNG TRÌNH", ws.GetRow(0).GetCell(0).StringCellValue);   // HM sau còn dò khối theo chữ này
    }

    [Fact]
    public void AnSo_ChiDongHM()
    {
        var (m, ws) = Mo(); var ops = new List<PlanOp>(); m.Sink = ops;
        Proc71.CtBangKhoiLuong(m, ws, false, true);
        var o = Assert.IsType<SetNumberFormat>(Assert.Single(ops));
        Assert.Equal(new[] { "O6" }, o.Cells); Assert.Equal(";;;", o.Format);
    }

    [Fact]
    public void Tat_KhongPhatThaoTac()
    {
        var (m, ws) = Mo(); var ops = new List<PlanOp>(); m.Sink = ops;
        Proc71.CtBangKhoiLuong(m, ws, false, false);
        Assert.Empty(ops);
    }

    [Fact]
    public void KhoaSoChu_BoKhoangTrang_NFC() =>
        Assert.Equal(PdfClipAudit.Key("Cọc đại\ntrà D1000"), PdfClipAudit.Key("Cọc đại trà ".Normalize(System.Text.NormalizationForm.FormD) + "D1000"));
}
