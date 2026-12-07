using System.Globalization;

namespace InAnG8.Core;

/// <summary>Số hiện cho người dùng luôn dạng Việt: "." nghìn, "," thập phân (người dùng 05/12/2026).
/// Dựng từ InvariantCulture (không phụ thuộc máy có dữ liệu vi-VN hay chế độ InvariantGlobalization).</summary>
public static class VnSo
{
    public static readonly CultureInfo Vn = Make();

    static CultureInfo Make()
    {
        var c = (CultureInfo)CultureInfo.InvariantCulture.Clone();
        c.NumberFormat.NumberGroupSeparator = ".";
        c.NumberFormat.NumberDecimalSeparator = ",";
        c.NumberFormat.PercentGroupSeparator = ".";
        c.NumberFormat.PercentDecimalSeparator = ",";
        return CultureInfo.ReadOnly(c);
    }
}
