namespace InAnG8.Core.Detect;

/// <summary>
/// Kết quả nhận dạng 1 file dự toán (tương ứng chuỗi <c>APP_Detect</c> của 7.1).
/// </summary>
/// <param name="Kind">0 = không phải dự toán, 1 = 1 hạng mục, 2 = nhiều hạng mục.</param>
/// <param name="HangMuc">Tên hạng mục ĐẦY ĐỦ: nhiều HM = các khối "HẠNG MỤC:"; 1 HM = tên đọc ở THKP (có thể rỗng).
/// Ký tự "|" trong tên đã đổi thành "/" như 7.1.</param>
/// <param name="Ex1">8 phần tử: sheet hệ 1 HM có hay không (THKP, GTH, DGCT, CT, GT, THVT, THXD, TB).</param>
/// <param name="Ex2">6 phần tử: sheet hệ nhiều HM có hay không (THKP, GTH, DGCT, CT, GT, TB).</param>
/// <param name="DuAn">Tên dự án ghi trong file ("Tên dự án: …").</param>
/// <param name="CongTrinh">Tên công trình ghi trong file ("Tên công trình: …").</param>
/// <param name="Error">Lỗi mở file (null = mở được).</param>
public sealed record DetectResult(int Kind, IReadOnlyList<string> HangMuc, bool[] Ex1, bool[] Ex2,
                                  string DuAn, string CongTrinh, string? Error)
{
    /// <summary>INAN-F28: tên các cột chèn thêm sau cột Khối lượng ở sheet Công trình (rỗng = file mẫu thường).</summary>
    public IReadOnlyList<string> CotThem { get; init; } = Array.Empty<string>();

    /// <summary>Số hạng mục như cột 2 của APP_Detect: 0 với file 1 HM (kể cả khi có tên HM), ≥ 2 với file nhiều HM.</summary>
    public int NHm => Kind == 2 ? HangMuc.Count : 0;

    /// <summary>Chuỗi y hệt <c>APP_Detect</c> (Tab ngăn cách) – để đối chiếu golden.</summary>
    public string ToApp71String()
    {
        static string Bits(bool[] a) => string.Concat(a.Select(b => b ? '1' : '0'));
        return string.Join('\t', Kind, NHm, string.Join('|', HangMuc), Bits(Ex1), Bits(Ex2), Error ?? "", DuAn, CongTrinh);
    }
}

/// <summary>
/// Nhận dạng file dự toán G8 – chuyển trung thành <c>APP_Detect</c> + <c>API_Detect</c> của macro 7.1 (inanDTG8_V6.bas).
/// </summary>
public static class DuToanDetector
{
    public static DetectResult Detect(string path)
    {
        DtWorkbook wb;
        try { wb = DtWorkbook.Open(path); }
        catch
        {
            return new DetectResult(0, Array.Empty<string>(), new bool[DtWorkbook.SheetCount], new bool[DtWorkbook.HmSheetCount],
                                    "", "", "Khong mo duoc file");
        }
        return Detect(wb);
    }

    /// <summary>Nhận dạng sổ đã nạp. Lưu ý: có thể đổi trạng thái hiện của sheet Giá tháng trong <paramref name="wb"/> (như 7.1).</summary>
    public static DetectResult Detect(DtWorkbook wb)
    {
        // --- API_Detect: thứ tự gọi giữ nguyên vì FindSheet(…, 5) làm hiện sheet Giá tháng ẩn ---
        var ex1 = new bool[DtWorkbook.SheetCount];
        var ex2 = new bool[DtWorkbook.HmSheetCount];
        int n1 = 0, n2 = 0;
        for (int k = 1; k <= DtWorkbook.SheetCount; k++)
        {
            ex1[k - 1] = wb.FindSheet1(k) != null;
            if (ex1[k - 1]) n1++;
        }
        for (int k = 1; k <= DtWorkbook.HmSheetCount; k++)
        {
            ex2[k - 1] = wb.FindSheet2(k) != null;
            if (ex2[k - 1]) n2++;
        }
        var blocks = wb.DetectHangMucBlocks();
        int nHm = blocks.Count;                       // 0 hoặc ≥ 2
        int nF = nHm >= 2 ? n2 : n1;

        // --- APP_Detect ---
        IReadOnlyList<string> names;
        if (nHm >= 2) names = blocks.Select(n => n.Replace("|", "/")).ToList();
        else if (nF > 0)
        {
            var h = wb.HmName1().Replace("|", "/");
            names = h.Length > 0 ? new[] { h } : Array.Empty<string>();   // 7.1: cột 3 = tên này (có thể rỗng)
        }
        else names = Array.Empty<string>();

        int kind = nF == 0 ? 0 : nHm >= 2 ? 2 : 1;
        var duAn = wb.ReadLabelText(1).Replace("\t", " ").Replace("\n", " ");
        var congTr = wb.ReadLabelText(2).Replace("\t", " ").Replace("\n", " ");
        var ct = kind == 0 ? null : kind == 2 ? wb.FindSheet2(4) : wb.FindSheet1(4);
        return new DetectResult(kind, names, ex1, ex2, duAn, congTr, null)
        {
            CotThem = ct == null ? Array.Empty<string>() : Plan.CtCot.Them(ct).Select(x => x.Ten).ToList(),
        };
    }
}
