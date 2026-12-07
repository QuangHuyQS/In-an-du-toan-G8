using System.Text;

namespace InAnG8.Core.Tong;

/// <summary>Báo cáo của <c>TongRun</c> (phần 4) và các file 7.1 ghi ra thư mục PDF.</summary>
public static class TongReport
{
    static readonly string Bar = new('=', 70);

    /// <summary>
    /// Báo cáo y như 7.1 (<c>gTongReport</c> / <c>_THU_TU_XUAT.txt</c>), dòng cách nhau vbCrLf.
    /// <paramref name="dryRun"/> = chạy khô (chưa xuất): mục chưa xuất hiện "(chay kho) &lt;tên PDF&gt;".
    /// Sau khi xuất, trạng thái lấy từ <see cref="TongJob.Done"/> / <see cref="TongJob.DupOf"/> / <see cref="TongJob.Note"/>.
    /// </summary>
    /// <summary>Dòng tiêu đề báo cáo (7.1 ghi "(V6.5)", bản 8 ghi "(ban 8)").</summary>
    public const string Title = "XUAT PDF THEO FILE TONG HOP (ban 8)";

    public static string Build(TongScanResult r, bool dryRun, DateTime now)
    {
        if (r.Error != null) return r.Error;
        var sb = new StringBuilder();
        sb.Append(Title + " - ").Append(now.ToString("yyyy-MM-dd HH:mm:ss")).Append("\r\n")
          .Append("File tong : ").Append(r.SumPath).Append("\r\n")
          .Append("Sheet     : ").Append(r.SheetName).Append("\r\n")
          .Append("Thu muc   : ").Append(r.OutFolder).Append("\r\n")
          .Append(Bar).Append("\r\n");
        int nOk = 0, nBad = 0, lastTop = 0;
        foreach (var j in r.Jobs)
        {
            if (j.Seq != lastTop)
            {
                var (nm, val) = r.RowText.TryGetValue(j.SumRow, out var t) ? t : ("", "");
                sb.Append(TongUtil.F00(j.Seq)).Append(" | ").Append(j.Label).Append(" | ").Append(nm)
                  .Append("  | gia tri: ").Append(val).Append("\r\n");
                lastTop = j.Seq;
            }
            sb.Append("   ").Append(j.Tag).Append(' ').Append(j.Nm).Append("\r\n");
            if (j.Done)
            {
                nOk++;
                sb.Append("        -> ").Append(Rel(j.OutPdf, r.OutFolder)).Append(j.Note.Length > 0 ? "   [" + j.Note + "]" : "").Append("\r\n");
            }
            else if (j.DupOf >= 0)
                sb.Append("        -> (chung PDF voi muc ").Append(r.Jobs[j.DupOf].Tag).Append(")\r\n");
            else if (j.Skip)
                sb.Append("        -> (khong in: da bo tick)\r\n");
            else if (j.Note == "Ngoai pham vi chay")
                sb.Append("        -> (khong chay: ngoai pham vi)\r\n");
            else if (dryRun && j.DetPath.Length > 0)
                sb.Append("        -> (chay kho) ").Append(Rel(j.OutPdf, r.OutFolder))
                  .Append(j.HmName.Length > 0 ? "   [HM: " + j.HmName + "]" : "").Append("\r\n");
            else
            {
                nBad++;
                sb.Append("        -> KHONG XUAT: ").Append(j.Note).Append("\r\n");
            }
            if (j.DetPath.Length > 0)
                sb.Append("           nguon: ").Append(j.DetPath).Append(KindText(j)).Append("\r\n");
        }
        sb.Append(Bar).Append("\r\n").Append(r.NTop).Append(" muc file tong -> ").Append(r.Jobs.Count)
          .Append(" muc in. Da xuat ").Append(nOk).Append(" PDF, khong xuat ").Append(nBad).Append(" muc.");
        return sb.ToString();
    }

    /// <summary>"  (THKP dong 19)" / "  (ca file)" / "  (sheet …)" / "  (in nguyen sheet …)".</summary>
    public static string KindText(TongJob j) => j.Kind switch
    {
        TongKind.Tb => "  (sheet " + j.SheetNm + ")",
        TongKind.Raw => "  (in nguyen sheet " + j.SheetNm + ")",
        _ => j.ThkpRow > 0 ? "  (THKP dong " + j.ThkpRow + ")" : "  (ca file)",
    };

    /// <summary><c>Mid$(.OutPdf, Len(outFolder) + 1)</c>.</summary>
    public static string Rel(string pdf, string outFolder) => pdf.Length > outFolder.Length ? pdf[outFolder.Length..] : "";

    /// <summary>
    /// Phần ghi đĩa của 7.1 (cả khi chạy khô): tạo thư mục PDF + các thư mục con giống nguồn, ghi
    /// <c>_THU_TU_XUAT.txt</c> (UTF-16 có BOM như <c>CreateTextFile(..., True, True)</c>).
    /// </summary>
    public static void WriteOutputs(TongScanResult r, string report)
    {
        if (r.Error != null || r.OutFolder.Length == 0) return;
        Directory.CreateDirectory(r.OutFolder);
        foreach (var sd in TongFilePlanner.SubDirsToCreate(r)) Directory.CreateDirectory(r.OutFolder + sd);
        try { File.WriteAllText(Path.Combine(r.OutFolder, "_THU_TU_XUAT.txt"), report, new UnicodeEncoding(false, true)); }
        catch { }       // 7.1: On Error Resume Next
    }
}
