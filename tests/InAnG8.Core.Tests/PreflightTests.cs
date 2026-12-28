using InAnG8.Core.Check;
using InAnG8.Core.Detect;
using InAnG8.Core.Tong;
using NPOI.HSSF.UserModel;
using NPOI.SS.UserModel;

namespace InAnG8.Core.Tests;

/// <summary>INAN-F27: soát trước khi in.</summary>
public class PreflightTests
{
    static ICell O(ISheet ws, int r, int c) => (ws.GetRow(r - 1) ?? ws.CreateRow(r - 1)).GetCell(c - 1, MissingCellPolicy.CREATE_NULL_AS_BLANK);
    static void Ghi(ISheet ws, int r, params object?[] v)
    {
        for (int i = 0; i < v.Length; i++)
            if (v[i] is string s) O(ws, r, i + 1).SetCellValue(s); else if (v[i] != null) O(ws, r, i + 1).SetCellValue(Convert.ToDouble(v[i]));
    }

    /// <summary>File 1 hạng mục đúng hoàn toàn; <paramref name="sua"/> làm sai 1 chỗ.</summary>
    static List<SoatMuc> Chay(Action<ISheet, ISheet, ISheet>? sua = null)
    {
        var wb = new HSSFWorkbook();
        var th = wb.CreateSheet("THKP hạng mục"); var g = wb.CreateSheet("Giá tổng hợp"); var ct = wb.CreateSheet("Công trình");
        Ghi(th, 1, "BẢNG TỔNG HỢP DỰ TOÁN CHI PHÍ XÂY DỰNG"); Ghi(th, 2, "Tên dự án: DỰ ÁN A"); Ghi(th, 3, "Tên công trình: NHÀ B");
        Ghi(th, 6, "STT", "NỘI DUNG CHI PHÍ", null, "CÁCH TÍNH", null, null, "HỆ SỐ", "GIÁ TRỊ\r\n(đ)", "KÝ HIỆU");
        Ghi(th, 7, "I", "CHI PHÍ TRỰC TIẾP", null, "VL + NC + M", null, null, null, 6000, "T");
        Ghi(th, 8, "1", "Chi phí Vật liệu", null, "A1", null, null, null, 3000, "VL"); Ghi(th, 9, null, "+", null, "Bảng giá tổng hợp", null, null, null, 3000, "A1");
        Ghi(th, 10, "2", "Chi phí Nhân công", null, "B1", null, null, null, 2000, "NC"); Ghi(th, 11, null, "+", null, "Bảng giá tổng hợp", null, null, null, 2000, "B1");
        Ghi(th, 12, "3", "Chi phí Máy", null, "C1", null, null, null, 1000, "M"); Ghi(th, 13, null, "+", null, "Bảng giá tổng hợp", null, null, null, 1000, "C1");
        Ghi(th, 14, null, "Chi phí chung", null, "T x 5%", null, null, null, 300, "C"); Ghi(th, 15, null, "Gián tiếp", null, "(C + LT)", null, null, null, 400, "GT"); Ghi(th, 16, null, "Nhà tạm", null, null, null, null, null, 100, "LT");
        Ghi(g, 1, "GIÁ XÂY DỰNG TỔNG HỢP HẠNG MỤC CÔNG TRÌNH");
        Ghi(g, 4, "STT", "Mã số", "Tên công tác", "Đơn vị", "Khối lượng", "Đơn giá (đ)", null, null, "Thành tiền (đ)");
        Ghi(g, 6, 1, "A", "x", "m", 1, 0, 0, 0, 1000, 500, 1000); Ghi(g, 7, 2, "B", "y", "m", 1, 0, 0, 0, 2000, 1500, 0);
        Ghi(g, 8, null, null, "TỔNG CỘNG", null, null, null, null, null, 3000, 2000, 1000);
        Ghi(ct, 1, "BẢNG DỰ TOÁN HẠNG MỤC CÔNG TRÌNH");
        for (int i = 1; i <= 4; i++) Ghi(ct, 6 + i, i, null, null, null, "AB.1", "Công tác " + i);
        sua?.Invoke(th, g, ct);
        var dt = new DtWorkbook(wb);
        return Preflight.Run(dt, DuToanDetector.Detect(dt));
    }

    [Fact] public void FileDung_KhongBao() => Assert.Empty(Chay());

    [Theory]
    [InlineData("Tên dự án: .", 1)] [InlineData("Tên dự án:", 1)] [InlineData("Tên dự án: A", 0)]
    public void TenTrong(string t, int n) => Assert.Equal(n, Chay((th, _, _) => Ghi(th, 2, t)).Count(m => m.Loai == SoatLoai.TenDuAn));

    [Fact]
    public void LechTong_TrongTHKP()
    {
        var m = Assert.Single(Chay((th, _, _) => Ghi(th, 7, null, null, null, null, null, null, null, 6500)));
        Assert.Equal(SoatLoai.TongHopLech, m.Loai); Assert.Contains("lệch 500", m.Text);
    }

    [Fact]
    public void LechVoiGiaTongHop()
    {
        var m = Assert.Single(Chay((_, g, _) => O(g, 7, 10).SetCellValue(1700)));
        Assert.Contains("Nhân công ghi 2.000", m.Text); Assert.Contains("2.200", m.Text);
    }

    [Fact]
    public void CachTinhGhiThuaKyHieu_NoiDungCho()
    {
        var m = Assert.Single(Chay((th, _, _) => O(th, 15, 8).SetCellValue(300)));
        Assert.Contains("không cộng LT", m.Text);
    }

    [Fact]
    public void OLoi_GopTheoSheet_BoCotKhongIn()
    {
        var m = Assert.Single(Chay((_, _, ct) => { foreach (int c in new[] { 13, 16, 20 }) O(ct, 8, c).SetCellErrorValue(FormulaError.REF.Code); }));
        Assert.Equal(SoatLoai.OLoi, m.Loai); Assert.Contains("2 ô lỗi #REF!: M8, P8", m.Text);
    }

    [Fact]
    public void Stt_NhayVaTrung_DongAnKhongBao()
    {
        Assert.Contains("2 → 5", Assert.Single(Chay((_, _, ct) => { O(ct, 9, 1).SetCellValue(5); O(ct, 10, 1).SetCellValue(6); })).Text);
        Assert.Contains("trùng số 2", Assert.Single(Chay((_, _, ct) => { O(ct, 9, 1).SetCellValue(2); O(ct, 10, 1).SetCellValue(3); })).Text);
        Assert.Empty(Chay((_, _, ct) => ct.GetRow(8).ZeroHeight = true));                                      // mục cố ý ẩn
        Assert.Empty(Chay((_, _, ct) => { O(ct, 9, 1).SetCellValue(1); O(ct, 10, 1).SetCellValue(2); }));      // phần mới đánh lại từ 1
    }

    [Fact]
    public void FileTong_SttPhanCap_VaSoKhongKhopFileChiTiet()
    {
        var dir = Path.Combine(Path.GetTempPath(), "inan_f27_" + Guid.NewGuid().ToString("N")); Directory.CreateDirectory(dir);
        try
        {
            void Luu(IWorkbook w, string n) { using var fs = File.Create(Path.Combine(dir, n)); w.Write(fs); }
            var ct = new HSSFWorkbook(); O(ct.CreateSheet("THKP"), 19, 8).SetCellValue(5000); Luu(ct, "ct.xls");
            var t = new HSSFWorkbook(); var ws = t.CreateSheet("TH");
            t.LinkExternalWorkbook("ct.xls", ct);
            string[] stt = { "1", "1.1", "1.2", "1.4", "2", "2.1" };
            for (int i = 0; i < stt.Length; i++) O(ws, i + 5, 1).SetCellValue(stt[i]);
            var ev = t.GetCreationHelper().CreateFormulaEvaluator();
            var evCt = ct.GetCreationHelper().CreateFormulaEvaluator();
            ev.SetupReferencedWorkbooks(new Dictionary<string, IFormulaEvaluator> { ["t.xls"] = ev, ["ct.xls"] = evCt });
            O(ws, 6, 3).SetCellFormula("[ct.xls]THKP!$H$19"); ev.EvaluateFormulaCell(O(ws, 6, 3));
            Luu(t, "t.xls");
            List<SoatMuc> Soat() => Preflight.RunTong(new TongBookCache(), Path.Combine(dir, "t.xls"), "TH");
            Assert.Contains("1.2 → 1.4 (dòng 8)", Assert.Single(Soat()).Text);      // số đang khớp
            O(ct.GetSheetAt(0), 19, 8).SetCellValue(5600); Luu(ct, "ct.xls");         // file chi tiết đổi, bảng tổng chưa cập nhật
            var m = Assert.Single(Soat(), x => x.Loai == SoatLoai.LinkLech);
            Assert.Equal(6, m.Row); Assert.Contains("5.000", m.Text); Assert.Contains("5.600", m.Text);
        }
        finally { Directory.Delete(dir, true); }
    }
}
