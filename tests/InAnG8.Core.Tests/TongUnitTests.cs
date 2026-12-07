using InAnG8.Core.Tong;
using NPOI.HSSF.UserModel;
using NPOI.XSSF.UserModel;

namespace InAnG8.Core.Tests;

/// <summary>INAN-T022: hàm nhỏ của phần đọc file tổng (không cần tmp).</summary>
public class TongUnitTests
{
    [Theory]
    [InlineData("1.%20SAN%20NEN%20LT%20DM38.xls", @"C:\a\thc\", @"C:\a\thc\1. SAN NEN LT DM38.xls")]
    [InlineData("Hoan%20tra%20tram%20bom/1.%20TH.xlsx", @"C:\a\thc\", @"C:\a\thc\Hoan tra tram bom\1. TH.xlsx")]
    [InlineData("../x/b.xls", @"C:\a\thc\", @"C:\a\x\b.xls")]
    [InlineData("file:///D:/!HUU%20PHUC/k.xlsm", @"C:\a\thc\", @"D:\!HUU PHUC\k.xlsm")]
    [InlineData("/DUTOAN/2020/He%20so.xls", @"C:\a\thc\", @"C:\DUTOAN\2020\He so.xls")]
    public void XlsxTarget_PhanGiaiNhuExcel(string raw, string baseDir, string expect)
        => Assert.Equal(expect, TongBook.ResolveXlsxTarget(raw, baseDir));

    [Theory]
    [InlineData("\u0001\u0001Dx\u0003y.xls", @"D:\x\y.xls")]
    [InlineData("\u0001\u0002DUTOAN\u0003a.xls", @"\DUTOAN\a.xls")]
    [InlineData("\u0001\u0004\u0004sub\u0003a.xls", @"..\..\sub\a.xls")]
    [InlineData("1. Choi nghi LT.xls", "1. Choi nghi LT.xls")]
    public void BiffPath_GiaiMa(string enc, string expect) => Assert.Equal(expect, TongBook.DecodeBiffPath(enc));

    [Fact]
    public void ToExcelForm_Xls_TenSoTrongNgoac()
    {
        var b = new TongBook(@"C:\a\thc\TH.xls", new HSSFWorkbook());
        Assert.Equal(@"+'C:\a\thc\[1. Choi nghi LT.xls]THKP hạng mục'!$H$18",
            b.ToExcelForm("+'[1. Choi nghi LT.xls]THKP hạng mục'!$H$18"));
        Assert.Equal(@"'C:\a\thc\[b.xls]Sheet1'!A1+'C:\a\[c.xls]X''y'!B2",
            b.ToExcelForm(@"[b.xls]Sheet1!A1+'[..\c.xls]X''y'!B2"));
        // chuỗi trong ngoặc kép giữ nguyên
        Assert.Equal("\"[x]a!\"&A1", b.ToExcelForm("\"[x]a!\"&A1"));
    }

    [Fact]
    public void ToExcelForm_Xlsx_SoThuTuKhongCoLienKet_GiuTenSo()
    {
        var b = new TongBook(@"C:\a\thc\T.xlsx", new XSSFWorkbook());
        // [0] = chính sổ này
        Assert.Equal(@"'C:\a\thc\[T.xlsx]S'!A1", b.ToExcelForm("[0]S!A1"));
        // không có externalLink thứ 5 → coi "5" là tên file (như 7.1 ghép thư mục sổ chứa)
        Assert.Equal(@"'C:\a\thc\[5]S x'!A1", b.ToExcelForm("'[5]S x'!A1"));
    }

    [Theory]
    [InlineData(647387303078.3094, "#,##0", "647.387.303.078")]
    [InlineData(6.1, "General", "6,1")]
    [InlineData(10, "General", "10")]
    [InlineData(1234.5, "#,##0.00", "1.234,50")]
    public void TextSo_TheoDauPhanCachExcel(double v, string fmt, string expect)
        => Assert.Equal(expect, TongUtil.FormatExcelNumber(v, fmt, TongLocale.Default));

    [Fact]
    public void FormatNghin_TheoLocaleHeThong()
        => Assert.Equal("2.713.247.241.493", TongUtil.VbaFormatThousands(2713247241493.1665, TongLocale.Default));

    [Theory]
    [InlineData("A", true)]
    [InlineData("B.1", true)]
    [InlineData("a", false)]
    [InlineData("II", false)]
    [InlineData("B.12", false)]
    public void PhanHdr(string a, bool expect) => Assert.Equal(expect, TongUtil.IsPartHdr(a));

    [Theory]
    [InlineData(@"C:\t\a.xls", @"C:\t\", "")]
    [InlineData(@"C:\t\6. TH Dien\a.xls", @"C:\t\", @"6. TH Dien\")]
    [InlineData(@"D:\x\a.xls", @"C:\t\", @"_NGOAI THU MUC TONG\")]
    [InlineData(@"c:\T\sub\a.xls", @"C:\t\", @"sub\")]
    public void ThuMucCon(string det, string sum, string expect) => Assert.Equal(expect, TongScanner.SubDir(det, sum));

    [Fact]
    public void ChonSheetTheoMuc()
    {
        var jobs = new List<TongJob> { new() { Seq = 7 }, new() { Seq = 7 }, new() { Seq = 8 }, new() { Seq = 9 } };
        TongScanner.ApplyRowSel(jobs, "7=1,2; 8=;x=3");
        Assert.Equal("1,2", jobs[0].Sel);
        Assert.Equal("1,2", jobs[1].Sel);
        Assert.Equal("0", jobs[2].Sel);
        Assert.Equal("", jobs[3].Sel);
    }
}
