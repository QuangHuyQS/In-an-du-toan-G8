using InAnG8.Core.Detect;

namespace InAnG8.Core.Plan;

/// <summary>Pha ĐỌC: chuyển 1:1 luồng APP_Run của 7.1 (1 HM: AlignAndExportOneWorkbook; nhiều HM: ProcessWorkbookNHM) thành PrintPlan.</summary>
public sealed class DuToanPlanner : IPlanner
{
    public (PrintPlan? Plan, string Message) Build(string path, PlanSettings s)
    {
        // API_ProcessFile: mở file (chỉ đọc) → UHCapture ngay → DetectTwoHangMuc → nhánh 1 HM / nhiều HM
        DtWorkbook dt;
        try { dt = DtWorkbook.Open(path); }
        catch { return (null, "Khong mo duoc file."); }
        var m = new PlanModel(dt);
        var uh = Proc71.UHCapture(m);

        var hmNames = dt.DetectHangMucBlocks();
        if (hmNames.Count >= 2)
        {
            // ProcessWorkbookNHM: thư mục = thư mục người dùng chọn (không kiểm tồn tại) hoặc cạnh file gốc
            var folder = (s.OutFolder ?? "").Length > 0 ? s.OutFolder : Path.GetDirectoryName(Path.GetFullPath(path))!;
            var (jobs, nmsg) = new NHmPlanner(m, s, hmNames).Build(uh, folder, BaseNameOf(Path.GetFileName(path)));
            if (jobs == null) return (null, nmsg);
            return (new PrintPlan { Source = Path.GetFullPath(path), Steps = m.Sink, Pdfs = jobs }, nmsg);
        }

        var pdf = Path.Combine(OutFolderFor(path, s.OutFolder), BaseNameOf(Path.GetFileName(path)) + ".pdf");
        var (job, msg) = new OneHmPlanner(m, s).Build(uh, pdf);
        if (job == null) return (null, msg);
        return (new PrintPlan { Source = Path.GetFullPath(path), Steps = m.Sink, Pdfs = new() { job } }, msg);
    }

    /// <summary>VBA <c>OutFolderFor</c>: thư mục người dùng chọn (nếu có thật) hoặc cạnh file gốc.</summary>
    static string OutFolderFor(string path, string userFolder)
    {
        var f = (userFolder ?? "").Trim(' ');
        if (f.Length > 0 && !Directory.Exists(f)) f = "";
        return f.Length > 0 ? f : Path.GetDirectoryName(Path.GetFullPath(path))!;
    }

    /// <summary>VBA <c>BaseNameOf</c>: bỏ phần sau dấu "." cuối cùng.</summary>
    static string BaseNameOf(string nm)
    {
        int p = nm.LastIndexOf('.');
        return p > 0 ? nm[..p] : nm;
    }
}
