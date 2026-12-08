using InAnG8.Core.Plan;
using Xunit;

namespace InAnG8.Core.Tests;

/// <summary>Tên file Excel lưu kèm PDF khi in («Lưu file Excel đã sửa khi in»): không bao giờ trùng file gốc.</summary>
public class XlsCopyTests
{
    [Fact]
    public void MacDinh_ThuMucConCanhPdf_GiuDuoiFileGoc()
    {
        var p = XlsCopy.PathFor(@"D:\PDF\1d_HM1 Lắp đặt.pdf", @"D:\DT\1d.xls", null);
        Assert.Equal(@"D:\PDF\Excel khi in\1d_HM1 Lắp đặt.xls", p);
        Assert.EndsWith(".xlsx", XlsCopy.PathFor(@"D:\PDF\a.pdf", @"D:\DT\a.xlsx", ""));
    }

    [Fact]
    public void ThuMucChon_TrungFileGoc_ThemHauTo()
    {
        // PDF cùng tên file gốc + người dùng chọn lưu Excel ngay thư mục gốc → không được ghi đè file gốc
        var p = XlsCopy.PathFor(@"D:\DT\9.2b.pdf", @"D:\DT\9.2b.xls", @"D:\DT");
        Assert.Equal(@"D:\DT\9.2b_khi in.xls", p);
        Assert.Equal(@"D:\DT\9.2B_khi in.xls", XlsCopy.PathFor(@"D:\PDF\9.2B.pdf", @"d:\dt\9.2b.xls", @"D:\DT"));
    }

    [Fact]
    public void ThuMucChon_KhacFileGoc_GiuTenPdf()
        => Assert.Equal(@"E:\Luu\x.xls", XlsCopy.PathFor(@"D:\PDF\x.pdf", @"D:\DT\x.xls", @"E:\Luu"));
}
