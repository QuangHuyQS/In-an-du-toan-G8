namespace InAnG8.Core.Plan;

/// <summary>
/// Tham số in 1 file – tương đương các đối số của APP_Run 7.1 + các biến toàn cục nó dùng (TongLoadUiOptions…).
/// Mặc định = mặc định của 7.1 (ẩn số 0, ẩn "Bằng chữ", viết HOA dòng tên ở THKP, Giá tháng ẩn cột Mã số).
/// </summary>
public sealed record PlanSettings
{
    /// <summary>Sheet in cho file 1 HM theo thứ tự (mã 1 THKP,2 GTH,3 ĐGCT,4 CT,5 GT,6 THVT,7 THXD,8 TB), có thể kèm hậu tố N/D (hướng), vd "8,1,2,3,4,5".</summary>
    public string Sel1 { get; init; } = "1,2,3,4,5";
    /// <summary>Thứ tự sheet file nhiều HM (mã 1 THKP,2 GTH,3 ĐGCT,4 CT,5 GT,6 TB), vd "6,1,2,3,4,5".</summary>
    public string SelN { get; init; } = "6,1,2,3,5";
    /// <summary>Sheet riêng từng HM "1,2,3;1,2;…" ("" = theo SelN).</summary>
    public string CustN { get; init; } = "";
    /// <summary>Số thứ tự HM "2,1,3" ("" = theo file).</summary>
    public string HmOrd { get; init; } = "";
    /// <summary>File nhiều HM: true = ghép 1 PDF; false = mỗi HM 1 PDF.</summary>
    public bool Ghep { get; init; }
    /// <summary>Tên PDF kèm tên HM.</summary>
    public bool TenHM { get; init; }
    /// <summary>Giá tổng hợp in cột Tổng cộng (L).</summary>
    public bool TongCot { get; init; }
    /// <summary>Thư mục lưu PDF ("" = cạnh file gốc).</summary>
    public string OutFolder { get; init; } = "";
    public string TenDuAn { get; init; } = "";
    public string TenCongTrinh { get; init; } = "";
    /// <summary>INAN-F23 (mới, 7.1 không có): ẩn dòng "Tên dự án:" / "Dự án:" ở cột A mọi sheet in.</summary>
    public bool AnDuAn { get; init; }
    /// <summary>INAN-F23: ẩn dòng "Tên công trình:" / "Công trình:" ở cột A mọi sheet in.</summary>
    public bool AnCongTrinh { get; init; }
    /// <summary>INAN-F25 (mới, 7.1 không có): sheet Công trình in tiêu đề "BẢNG KHỐI LƯỢNG HẠNG MỤC…" thay "BẢNG DỰ TOÁN HẠNG MỤC…".</summary>
    public bool TieuDeKL { get; init; }
    /// <summary>INAN-F25: sheet Công trình không in con số G8 ghi ở cột O dòng "HM" (3 / 4…, không phải khối lượng).</summary>
    public bool AnSoHM { get; init; }
    /// <summary>INAN-F28: sheet Công trình in cả các cột chèn thêm sau cột Khối lượng (vd khối lượng phân khai, còn lại).</summary>
    public bool CotThemCT { get; init; }
    /// <summary>INAN-F28: sheet Công trình không in cột E «Mã hiệu công tác».</summary>
    public bool AnMaHieuCT { get; init; }
    /// <summary>Tên HM mới khi in, theo thứ tự HM trong file ("" = giữ).</summary>
    public IReadOnlyList<string> HmRename { get; init; } = Array.Empty<string>();
    public bool ShowZeros { get; init; }
    public bool KeepBangChu { get; init; }
    public bool NoUpper { get; init; }
    public bool GtShowMaSo { get; init; }
    /// <summary>Khổ giấy mọi sheet: "A4" (mặc định, như 7.1) hoặc "A3".</summary>
    public string Paper { get; init; } = "A4";

    /// <summary>Đọc tham_so.txt của bộ golden (sel1=…, selN=…, custN=…).</summary>
    public static PlanSettings FromThamSo(string path, string outFolder)
    {
        var d = File.ReadAllLines(path).Where(l => l.Contains('='))
            .ToDictionary(l => l[..l.IndexOf('=')], l => l[(l.IndexOf('=') + 1)..]);
        return new PlanSettings
        {
            Sel1 = d.GetValueOrDefault("sel1", "1,2,3,4,5"),
            SelN = d.GetValueOrDefault("selN", "6,1,2,3,5"),
            CustN = d.GetValueOrDefault("custN", ""),
            OutFolder = outFolder,
        };
    }
}

/// <summary>Pha ĐỌC: file dự toán + tham số → PrintPlan (đủ thao tác để host tái tạo đúng bản dàn trang của 7.1).</summary>
public interface IPlanner
{
    /// <summary>null + lý do nếu không phải file dự toán / không có sheet nào để in.</summary>
    (PrintPlan? Plan, string Message) Build(string path, PlanSettings s);
}
